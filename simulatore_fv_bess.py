"""
SIMULATORE FV + BESS - VALUTAZIONE TECNICO-ECONOMICA A PASSO QUARTORARIO SU 20 ANNI
===================================================================================

COME SI USA
  1. Compila la sezione 1 - PARAMETRI (file, impianto, BESS, configurazioni, economia).
  2. Metti nella stessa cartella dello script il file consumi del cliente e il file prezzi GME.
  3. Lancia:  python simulatore_fv_bess.py
     Le coordinate del sito sono LAT e LON; se valgono None vengono ricavate da INDIRIZZO (OpenStreetMap):
     se l'indirizzo non viene trovato il programma si ferma e chiede di inserire LAT e LON.

INPUT
  - Consumi quartorari del cliente: export del distributore (uno o più POD, anche su più fogli)
    oppure tabella semplice data-ora | kWh (anche oraria: viene ripartita sui 4 quarti d'ora).
  - Prezzi GME "Dati storici MGP" dell'anno (foglio Prezzi): la zona del sito è il prezzo di
    VENDITA (ritiro dedicato), il PUN Index è la base del prezzo di ACQUISTO.
  - Producibilità FV: scaricata da PVGIS (API) per le coordinate dell'indirizzo.

STRUTTURA DEL CODICE
  1  PARAMETRI               tutto ciò che cambia da una commessa all'altra
  2  CONSUMI                 file del cliente -> anno storico quartorario (somma dei POD)
  3  BOOTSTRAP               anno storico -> 20 anni di consumi (giorni simili + crescita lineare)
  4  PREZZI                  file GME -> prezzi di vendita e di acquisto per i 20 anni
  5  FOTOVOLTAICO            indirizzo -> coordinate -> PVGIS -> produzione per kWp
  6  SIMULAZIONE ENERGETICA  bilancio quartorario FV / BESS / rete con degrado della batteria
  7  VALUTAZIONE ECONOMICA   flussi differenziali, VAN, payback
  8  MATRICI E OTTIMO        griglia FV x BESS, vincoli (budget, VAN, payback), ottimi singoli e combinati
  9  GRAFICI
  10 EXCEL
  11 PROGRAMMA PRINCIPALE
  12 RELAZIONE               relazione Word sulla simulazione a 20 anni (anno cliente facoltativo)
  13 VALUTAZIONE ACCUMULO    solo impianti senza BESS: conviene un accumulo e di che taglia
  14 SUPERFICIE ED EMISSIONI numero di moduli, superficie a terra o integrata, CO2 evitata
  15 BUSINESS PLAN           secondo documento Word, taglio economico-finanziario, sulla configurazione proposta

"""

import os
import sys
import json
import math
import time
import warnings
from datetime import date, timedelta

import numpy as np
import pandas as pd

warnings.filterwarnings("ignore", category=FutureWarning)
try:                                    # console Windows: evita errori con caratteri come € o à
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass
try:
    from numba import njit
    NUMBA = True
except ImportError:                     # senza numba: stesso codice in Python puro, più lento
    NUMBA = False

    def njit(*args, **kwargs):
        if args and callable(args[0]):
            return args[0]
        return lambda f: f


# #####################################################################################
#  1. PARAMETRI
# #####################################################################################

# ---- 1.1 File di input e di output ---------------------------------------------------
FILE_CONSUMI = "export.xlsx"            # consumi quartorari inviati dal cliente (xlsx o csv)
UNITA_CONSUMI = "kWh"                   # 'kWh' = energia per intervallo | 'kW' = potenza media
FILE_PREZZI = "Anno_2025_12_15.xlsx"    # GME > Esiti > Elettricità > MGP > Statistiche > Dati storici
CARTELLA_OUTPUT = "output"

# ---- 1.2 Sito ------------------------------------------------------------------------
INDIRIZZO = "Località S. Martino Bocena, 370, 52044 Cortona AR"                          # es. "Via Roma 10, 57014 Collesalvetti LI"; vuoto = chiesto all'avvio
ZONA_MERCATO = "CNOR"                   # zona di mercato del sito (prezzo di vendita): Toscana = CNOR; da impostare
LAT = 43.29                              # latitudine del sito in gradi decimali (es. 43.2901); None = ricavata da INDIRIZZO
LON = 11.97                              # longitudine del sito in gradi decimali (es. 11.9712); None = ricavata da INDIRIZZO
                                        # con LAT e LON indicati l'indirizzo serve solo come nome del sito in relazione;
                                        # se sono None e l'indirizzo non viene trovato, il programma si ferma con un messaggio

# ---- 1.3 Impianto fotovoltaico -------------------------------------------------------
# Una riga per ogni esposizione. quota = frazione della potenza totale (viene normalizzata). es. quota 0.5; nome="est" azimuth= -90
# vuol dire che il 50% della poteza totale è a est;
# azimut: 0 = Sud, -90 = Est, +90 = Ovest.  inclinazione None = ottimale calcolata da PVGIS.
FALDE = [
    dict(nome="Falda Sud", quota=1.0, inclinazione=30, azimut=0),
    # dict(nome="Est",   quota=0.5, inclinazione=10, azimut=-90),
    # dict(nome="Ovest", quota=0.5, inclinazione=10, azimut=90),
]
PERDITE_SISTEMA_PCT = 14.0              # perdite PVGIS (cavi, inverter, sporcamento, mismatch) [%]
MONTAGGIO = "free"                      # 'free' (a terra / pensilina) | 'building' (integrato)
METEO = "casuale"                       # 'casuale': ogni anno simulato usa il meteo di un anno PVGIS 2005-2023 estratto a sorte (ripetibile con SEED; realistico, conserva i giorni nuvolosi consecutivi)
                                        # 'medio'  : media degli anni (profilo liscio, meno giorni nuvolosi)
DEGRADO_FV_PRIMO_ANNO = 0.020           # perdita di produzione nel primo anno
DEGRADO_FV_ANNUO = 0.0045              # perdita lineare negli anni successivi
RAPPORTO_AC_DC = 0.85                   # potenza inverter / potenza moduli (es. 255 kW / 300 kWp = 0.85): la produzione oltre la
                                        # potenza inverter viene tagliata (clipping). None = inverter >= moduli, nessun taglio
                                        # (con None si assume inverter = potenza moduli: in pratica nessun taglio; il valore
                                        #  serve anche in 'DC' come limite di FV + scarica BESS, vedi ACCOPPIAMENTO_BESS)
LIMITE_IMMISSIONE_KW = None             # potenza massima immessa in rete [kW]; None = nessun limite

# ---- 1.4 Batteria (BESS) -------------------------------------------------------------
CON_BESS = True                         # False = solo fotovoltaico (le matrici avranno solo BESS = 0)
                                        # (anche None = nessun accumulo; senza accumulo a fine simulazione il modello
                                        #  valuta se un accumulo converrebbe e propone un intervallo di capacità)
ACCOPPIAMENTO_BESS = "AC"               # 'AC': BESS con proprio convertitore (PCS) a valle degli inverter FV; l'energia
                                        #       tagliata dagli inverter (clipping) è persa; potenza BESS indipendente
                                        # 'DC': inverter ibrido, BESS lato moduli: recupera il clipping, una conversione in
                                        #       meno in carica, ma FV + scarica BESS <= potenza inverter (RAPPORTO_AC_DC)
                                        # None: nessun accumulo (come CON_BESS = False)
RENDIMENTO_INVERTER = 0.97              # solo 'DC': rendimento DC/AC dell'inverter ibrido
RISERVA_CLIPPING_DC = False             # solo 'DC': la batteria lascia libero lo spazio per l'energia che l'inverter
                                        # taglierà più tardi nella giornata (previsione della giornata considerata esatta,
                                        # quindi stima ottimistica). False = carica appena c'è surplus: la batteria spesso
                                        # è già piena quando arriva il clipping e quasi nulla viene recuperato
SOC_MIN = 0.10                          # stato di carica minimo
SOC_MAX = 0.95                          # stato di carica massimo
C_RATE = 0.5                            # potenza BESS [kW] = capacità [kWh] x C_RATE
RENDIMENTO_ROUND_TRIP = 0.92            # energia restituita / energia assorbita (AC-AC)
                                        
AUTOSCARICA_MENSILE = 0.02
DEGRADO_CALENDARIO_ANNUO = 0.010        # perdita di capacità anche a riposo
CURVA_DEGRADO_CICLI = [                 # dalla scheda tecnica: (cicli equivalenti, capacità residua SoH)
    (0, 1.00), (2000, 0.93), (4000, 0.87), (6000, 0.80), (8000, 0.74)]
SOH_FINE_VITA = 0.70                    # sotto questa capacità residua la batteria è esaurita
SOSTITUZIONE_A_FINE_VITA = False         # True = quando il SoH simulato scende a SOH_FINE_VITA si compra una batteria nuova
                                        # (costo in 1.8); l'anno non è fisso: dipende dai cicli fatti e dal degrado di calendario
# Arbitraggio (solo BESS in AC, installato dietro il contatore del cliente)
# Ogni giorno, noti i prezzi del giorno dopo (MGP), il BESS compra energia dalla rete nei quarti d'ora più economici
# (al prezzo di acquisto del cliente: PUN x (1 + perdite) + componenti) e la usa per i consumi del cliente nei quarti
# d'ora più cari. Il guadagno è la differenza tra il costo evitato e il costo della carica.
#   - l'energia comprata dalla rete non è rinnovabile: non riceve il premio e non conta come energia condivisa
#     (in 'distanza' quella parte del BESS non lavora in autoconsumo a distanza) né come autoconsumo
#   - il fotovoltaico ha la precedenza: il surplus FV carica il BESS come sempre; la rete carica solo lo spazio
#     rimasto (lasciando libero quello per il surplus FV atteso nel resto della giornata), fino a
#     ARBITRAGGIO_QUOTA_CAPACITA della capacità utile
#   - un giorno si fa arbitraggio solo se: prezzo dei quarti cari x RENDIMENTO_ROUND_TRIP - prezzo medio di carica
#     >= SPREAD_MINIMO_EUR_MWH; si scarica nei quarti d'ora che rispettano questa condizione
ARBITRAGGIO = False                     # True = attiva l'arbitraggio (ignorato con BESS in 'DC' o senza BESS)
ARBITRAGGIO_QUOTA_CAPACITA = 0.5        # quota della capacità utile (tra SOC_MIN e SOC_MAX) caricabile dalla rete
SPREAD_MINIMO_EUR_MWH = 30              # margine minimo per kWh comprato perché l'arbitraggio convenga [€/MWh]; copre in
                                        # parte l'usura (i cicli in più sono già contati nel degrado e nelle sostituzioni)

# ---- 1.5 Configurazioni da analizzare ------------------------------------------------
FV_MIN_KWP, FV_MAX_KWP, FV_PASSO_KWP = 100, 400, 10        # griglia delle taglie FV
BESS_MIN_KWH, BESS_MAX_KWH, BESS_PASSO_KWH = 300, 800, 10   # griglia delle capacità BESS
CONFIGURAZIONE_DA_ANALIZZARE = None     # (kWp, kWh) mostrata nei grafici di dettaglio, es. (275, 200);
                                        # None = configurazione ottima tecnico-economica
CONFRONTI = []  # coppie da confrontare voce per voce ((kWp, kWh), (kWp, kWh)), ...], [] = nessun confronto (il foglio Confronti non viene creato)

# Scelta della configurazione ottima (vedi sezione 8)
# Ogni configurazione della griglia ha un costo (CAPEX), un'autosufficienza (quota dei consumi coperta da FV + BESS;
# in 'distanza' = copertura dei consumi con energia condivisa), un VAN, un payback e un'energia immessa non condivisa.
#   1) VINCOLI: si scartano le configurazioni con CAPEX > BUDGET_CLIENTE_EUR (vincolo rigido), PbP > PBP_MAX_ANNI
#      e VAN < VAN_MINIMO_EUR. Su quelle rimaste (ammissibili) si calcolano TUTTI gli ottimi qui sotto.
#   2) OTTIMI SU UN SOLO OBIETTIVO ("se vuoi ottimizzare X, questa è la configurazione migliore"):
#      'autosufficienza'  autosufficienza massima                   'van'          VAN massimo
#      'pbp'              payback minimo                            'capex'        investimento minimo
#      'min_immessa'      minima energia immessa e non condivisa (energia venduta senza premio)
#   3) OTTIMI COMBINATI: ogni indicatore è riportato su una scala 0-1 tra la configurazione ammissibile peggiore (0)
#      e la migliore (1); il punteggio è la media pesata con i pesi PESI_OTTIMO_...; vince il punteggio più alto.
#      'assoluto'    CAPEX minimo + autosufficienza massima + payback minimo + VAN massimo (PESI_OTTIMO_ASSOLUTO)
#      'finanziario' VAN massimo + payback minimo                                         (PESI_OTTIMO_FINANZIARIO)
#      'energetico'  autosufficienza massima + minima energia immessa non condivisa       (PESI_OTTIMO_ENERGETICO)
#      'prudente'    CAPEX minimo + payback minimo: poco capitale, rientro rapido         (PESI_OTTIMO_PRUDENTE)
#      più quelli definiti in OTTIMI_PERSONALIZZATI
#   4) ALTRI CRITERI (facoltativi):
#      'ginocchio'   sul grafico CAPEX -> autosufficienza la frontiera efficiente sale ripida all'inizio e poi si
#                    appiattisce: il ginocchio è il punto in cui la curva "piega"
#      'target'      la configurazione più economica che raggiunge AUTOSUFFICIENZA_TARGET
# In Excel (foglio Ottimo_tecnoeconomico), nel grafico 11 e in relazione compaiono sempre tutti gli ottimi;
# CRITERIO_OTTIMO decide quale è la configurazione proposta (matrici, grafici di dettaglio, relazione, business plan).
# Pesi: indicatori ammessi 'capex', 'autosufficienza', 'pbp', 'van', 'immessa_non_condivisa', 'autoconsumo'.
# Il verso (minimo o massimo) è già fissato dal programma: si indica solo l'importanza, es. 2 = conta il doppio, 0 = ignorato.
PESI_OTTIMO_ASSOLUTO    = {"capex": 1,   "autosufficienza": 2, "pbp": 1.5, "van": 1.5}
PESI_OTTIMO_FINANZIARIO = {"van": 1.5, "pbp": 1}
PESI_OTTIMO_ENERGETICO  = {"autosufficienza": 2, "immessa_non_condivisa": 1}
PESI_OTTIMO_PRUDENTE    = {"capex": 1.5, "pbp": 1.5}
OTTIMI_PERSONALIZZATI = {}              # altri ottimi combinati: {"nome": {indicatore: peso}}, es. {"mio": {"van": 2, "autosufficienza": 1}}
BUDGET_CLIENTE_EUR = None               # investimento massimo disponibile [€]; le configurazioni con CAPEX superiore sono
                                        # escluse. Se nessuna rientra viene segnalato e indicata la più vicina. None = nessun limite
CRITERIO_OTTIMO = "assoluto"            # configurazione proposta: 'assoluto' | 'finanziario' | 'energetico' | 'prudente' |
                                        # 'autosufficienza' | 'van' | 'pbp' | 'capex' | 'min_immessa' | 'ginocchio' | 'target'
                                        # (oppure il nome di un ottimo in OTTIMI_PERSONALIZZATI)
AUTOSUFFICIENZA_TARGET = 0.75           # criterio 'target': quota dei consumi da coprire
COSTO_MAX_PUNTO_EUR = 60000              # criterio 'costo_marginale': € di CAPEX accettati per +1 punto %
                                        # (dalla rev7 il criterio 'costo_marginale' è stato tolto: valore non più usato)
PBP_MAX_ANNI = 6                       # vincolo per tutti i criteri: escluse le configurazioni con payback semplice > 12 anni
VAN_MINIMO_EUR = 0                      # vincolo per tutti i criteri: escluse le configurazioni con VAN < 0 €

# ---- 1.6 Consumi e bootstrap ---------------------------------------------------------
ANNO_INIZIO = 2027                      # primo anno di esercizio
VITA_UTILE = 20                         # anni simulati e orizzonte del VAN
CRESCITA_CONSUMI = 0.01                 # crescita LINEARE annua: anno k = storico x (1 + k x 1%)
MODALITA_CRESCITA_CONSUMI = "costante"  # come variano i consumi del file del cliente (vale per 20 anni e per l'anno cliente):
                                        # 'costante': tutti gli anni = consumi forniti x (1 + AUMENTO_CONSUMI)
                                        # 'lineare' : anno k = consumi forniti x (1 + k x CRESCITA_CONSUMI)
                                        # 'scalini' : aumenti a gradini definiti in SCALINI_CONSUMI
AUMENTO_CONSUMI = 0.07                  # 'costante': +10% sui consumi forniti per tutto l'orizzonte
SCALINI_CONSUMI = [(1, 0.10), (6, 0.05)]  # 'scalini': (anno da cui vale, aumento che si aggiunge); qui +10% dal 1° anno e
                                        # +15% dal 6°. Indicando tutti gli anni si decide l'aumento anno per anno
FINESTRA_BOOTSTRAP_GIORNI = 15          # ogni giorno simulato pesca un giorno storico simile entro +-15 gg
SEED = 42                               # numero che fissa le estrazioni casuali (giorni del bootstrap e anni meteo PVGIS):
                                        # stesso seed = stessi consumi, stesso meteo, stessi risultati a ogni lancio.
                                        # Cambiandolo (es. 1, 2, 3) si ottiene un altro scenario ugualmente plausibile:
                                        # utile per verificare che la configurazione ottima non dipenda dal caso

# ---- 1.7 Prezzi dell'energia ---------------------------------------------------------
# Vendita: prezzo zonale (colonna ZONA_MERCATO del file GME) - COSTI_VENDITA.
# Acquisto: PUN Index x (1 + perdite di rete) + somma delle altre componenti in €/kWh.
# Le voci "STIMA" vanno sostituite con la bolletta del cliente o le tabelle ARERA della sua classe.
COMPONENTI_ACQUISTO = {
    "perdite_rete":            0.10,     # frazione, BT 10% (MT 3,8%) - ARERA TIS
    "spread_fornitore":        0.015,    # €/kWh - STIMA, da contratto
    "dispacciamento":          0.01155,  # €/kWh - corrispettivi 2026
    "capacita":                0.0116,   # €/kWh - media II-III trim. 2026 (0,007247 e 0,015941) BT
    "trasporto_quota_energia": 0.008,    # €/kWh - STIMA, classe BTA/MTA
    "oneri_ASOS_ARIM":         0.025,    # €/kWh - STIMA, ARERA del. 227/2026/R/com
    "accisa":                  0.0125,   # €/kWh - D.Lgs 504/95, primi 200 MWh/mese
}
COSTI_VENDITA_EUR_KWH = 0.0             # €/kWh tolti a ogni kWh venduto (corrispettivi GSE / trader); 0 = pagato al prezzo zonale
PREZZO_MEDIO_ANNO1_EUR_MWH = None       # il file GME dà l'andamento di un anno storico (2025, CNOR medio 116,8 €/MWh).
                                        # Se si indica un valore (es. 100 da forward) tutti i prezzi del file vengono riscalati
                                        # per avere quella media nel primo anno, mantenendo la forma oraria e stagionale.
                                        # None = prezzi del file così come sono
VARIAZIONE_PREZZO_ACQUISTO = 0.02       # variazione annua composta del prezzo di acquisto (intero, componenti comprese)
                                        # dal 2° anno: anno k = prezzo anno 1 x (1 + 2%)^(k-1); 0 = prezzi costanti per 20 anni
VARIAZIONE_PREZZO_VENDITA = 0.0         # come sopra, per il prezzo di vendita
CONFIGURAZIONE = "distanza"             # 'distanza': autoconsumo a distanza - tutta l'energia prodotta è venduta in rete e
                                        #   sull'energia condivisa (minimo orario tra immessa e consumata) si riceve il premio
                                        #   INCENTIVO_AUTOCONSUMO_EUR_KWH; nessuna riduzione della spesa per l'energia acquistata
                                        # 'sito': impianto nel sito del cliente (minore acquisto di energia + vendita eccedenze)
QUOTA_PREMIO_PRODUTTORE = 0.55          # 'distanza': il premio sull'energia condivisa fino al 55% dell'energia immessa resta al
                                        #   produttore; quello sull'eccedenza va a finalità sociali (escluso da VAN e payback)
CONTRIBUTO_ARERA_EUR_KWH = 0.0          # 'distanza': eventuale restituzione di componenti tariffarie sull'energia condivisa

# ---- 1.8 Economia --------------------------------------------------------------------
CAPEX_FV_CURVA = [(100, 1300),(200, 1250), (300, 1050),(350, 1000),(400, 950), (500, 900),(600, 840), (700,800), (1000, 720)]   # (kWp, €/kWp) chiavi in mano, interpolata
CAPEX_FV_FISSO = 0                  # € progettazione, pratiche, connessione
CAPEX_BESS_EUR_KWH = 200
CAPEX_BESS_FISSO = 10000                 # € opere, quadri, pratiche antincendio
OPEX_FV_EUR_KWP_ANNO = 12
OPEX_BESS_PCT_CAPEX = 0.015
ASSICURAZIONE_PCT_CAPEX = 0
INFLAZIONE_OPEX = 0.02
ANNO_SOSTITUZIONE_INVERTER = None         # None = mai
COSTO_INVERTER_EUR_KWP = 0
SOSTITUZIONE_INVERTER_PCT_CAPEX = 0.10  # costo della sostituzione inverter nell'anno ANNO_SOSTITUZIONE_INVERTER, in % del CAPEX FV
                                        # (None = si usa COSTO_INVERTER_EUR_KWP)
COSTO_SOSTITUZIONE_BESS_EUR_KWH = 150   # prezzo di oggi
CALO_PREZZO_BESS_ANNUO = 0.03           # riduzione annua del costo di sostituzione
TASSO_ATTUALIZZAZIONE = 0.03
INCENTIVO_AUTOCONSUMO_EUR_KWH = 0.11    # €/kWh riconosciuti su ogni kWh autoconsumato (diretto + da BESS), per tutti gli anni
                                        # simulati e senza variazioni nel tempo; si somma al risparmio in bolletta. 0 = nessun incentivo
                                        # con CONFIGURAZIONE = 'distanza' è il premio sull'energia condivisa

# ---- 1.9 Output ----------------------------------------------------------------------
ESPORTA_CONSUMI_20ANNI = True           # CSV con i 20 anni di consumi generati dal bootstrap
MOSTRA_GRAFICI = True                  # True apre le finestre oltre a salvare i PNG
# Il programma esegue due analisi, con le stesse configurazioni e gli stessi parametri:
#   - "20 anni"       : consumi generati con il bootstrap, prezzi e degrado anno per anno, VAN e payback sui 20 anni
#   - "anno cliente"  : un solo anno con i consumi del cliente così come li ha forniti (nessun bootstrap), meteo PVGIS
#                       di un anno rappresentativo; economia semplificata (beneficio del primo anno, payback semplice)
# Grafici in output/grafici_20anni e output/grafici_anno_cliente; matrici Excel con entrambi i blocchi.
GENERA_RELAZIONE = True                 # True = scrive la relazione Word sull'analisi "anno cliente" (output/relazione_...docx)
GENERA_RELAZIONE_ANNO_CLIENTE = False   # la relazione a 20 anni è sempre scritta; True = anche quella sull'anno cliente
COMMITTENTE = ""                        # nome del committente da riportare in relazione (vuoto = non indicato)
GENERA_BUSINESS_PLAN = True             # True = scrive anche il business plan (output/business_plan_FV_BESS.docx) sulla
                                        # configurazione proposta: investimento, ricavi, flussi di cassa, indicatori, sensibilità
FILE_MASCHERINA = ""                    # mascherina Erre Energie (.docx con la sola prima pagina): viene usata come
                                        # copertina e la relazione segue in una nuova sezione senza intestazione e piè di
                                        # pagina. Vuoto o file assente = relazione senza copertina aziendale

# ---- 1.10 Superficie ed emissioni ----------------------------------------------------
POTENZE_MODULI = {550: (2.278, 1.134), 650: (2.384, 1.303), 720: (2.384, 1.303)}   # W: (lunghezza, larghezza) m, valori tipici
                                        # per ogni potenza: (lunghezza, larghezza) del modulo in metri, da scheda tecnica
MODULI_IN_ALTEZZA = 2                   # moduli per fila, in verticale (2 = due moduli in verticale)
DISTANZA_FILE_M = None                  # passo tra le file a terra [m]; None = calcolato per non ombreggiare a mezzogiorno del 21/12
FATTORE_AREA_TERRA = 1.25               # +25% di terreno per viabilità, recinzione, cabine, fasce di rispetto (favorevolezza media)
FATTORE_AREA_INTEGRATO = 1.10           # impianto integrato o complanare: +10% sull'area dei moduli per bordi e spazi di servizio
# Strutture (pensiline) a terra: il passo tra le file si calcola da solo (DISTANZA_FILE_M = None)
DISPOSIZIONE_MODULI = "verticale"       # 'verticale': lato lungo del modulo in pendenza | 'orizzontale': lato corto in pendenza
MODULI_PER_STRUTTURA = 12               # moduli affiancati lungo ogni struttura (struttura = MODULI_IN_ALTEZZA x 12 moduli)
DISTANZA_STRUTTURE_M = 0.5              # spazio tra due strutture affiancate nella stessa fila [m]
STRUTTURE_PER_FILA = None               # strutture in ogni fila; None = scelte per un campo RAPPORTO_CAMPO volte più largo che profondo
RAPPORTO_CAMPO = 1.5                    # larghezza (est-ovest) / profondità (nord-sud) del campo se STRUTTURE_PER_FILA = None
ALTEZZA_BORDO_INFERIORE_M = 0.8         # altezza da terra del bordo basso dei moduli (solo per il disegno della sezione)
FATTORE_EMISSIONE_KGCO2_KWH = 0.1926    # kg CO2/kWh consumato - ISPRA, Rapporto 430/2026, consumi elettrici 2024

NOMI_PARAMETRI = [k for k in dict(globals()) if k.isupper() and k not in ("NUMBA",)]


# #####################################################################################
#  COSTANTI E FUNZIONI DI SERVIZIO
# #####################################################################################
DT = 0.25                               # ore per passo (15 minuti)
Q_GIORNO = 96                           # quarti d'ora al giorno
GIORNI_ANNO = 365                       # anni simulati da 365 giorni (29 febbraio escluso)
Q_ANNO = Q_GIORNO * GIORNI_ANNO


def pasqua(y):
    a, b, c = y % 19, y // 100, y % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    return date(y, (h + l - 7 * m + 114) // 31, ((h + l - 7 * m + 114) % 31) + 1)


def festivi(y):
    fissi = [(1, 1), (1, 6), (4, 25), (5, 1), (6, 2), (8, 15), (11, 1), (12, 8), (12, 25), (12, 26)]
    return {date(y, m, d) for m, d in fissi} | {pasqua(y) + timedelta(days=1)}


def tipo_giorno(giorni):
    """0 = feriale, 1 = sabato, 2 = domenica o festivo."""
    fest = set().union(*[festivi(y) for y in set(giorni.year)])
    wd = np.asarray(giorni.weekday)
    t = np.where(wd == 5, 1, np.where(wd == 6, 2, 0))
    t[np.array([d.date() in fest for d in giorni])] = 2
    return t


def giorno_anno(giorni):
    """Giorno dell'anno 0..364 (il 29/2 vale come 28/2)."""
    cum = np.array([0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334])
    m, d = np.asarray(giorni.month), np.asarray(giorni.day)
    return cum[m - 1] + np.where((m == 2) & (d == 29), 28, d) - 1


def calendario():
    """Giorni degli anni simulati (365 per anno)."""
    gg = pd.date_range(f"{ANNO_INIZIO}-01-01", f"{ANNO_INIZIO + VITA_UTILE - 1}-12-31", freq="D")
    return gg[~((gg.month == 2) & (gg.day == 29))]


def abbina_giorni(target, riferimento, rng=None, finestra=15):
    """Per ogni giorno target sceglie un giorno di riferimento dello stesso tipo
    (feriale/sabato/festivo) vicino nel calendario.
    rng=None -> il più vicino (a parità, il più recente); rng -> estrazione casuale entro +-finestra."""
    t_doy, t_tipo = giorno_anno(target), tipo_giorno(target)
    r_doy, r_tipo = giorno_anno(riferimento), tipo_giorno(riferimento)
    scelta = np.empty(len(target), dtype=int)
    for i in range(len(target)):
        dist = np.abs(r_doy - t_doy[i])
        dist = np.minimum(dist, 365 - dist)
        stesso = r_tipo == t_tipo[i]
        if not stesso.any():
            stesso[:] = True
        if rng is None:
            d = np.where(stesso, dist, 9999)
            scelta[i] = np.where(d == d.min())[0][-1]
        else:
            w = finestra
            cand = np.where(stesso & (dist <= w))[0]
            while len(cand) == 0:                       # pochi dati: allargo la finestra
                w *= 2
                cand = np.where(stesso & (dist <= w))[0]
            scelta[i] = rng.choice(cand)
    return scelta


def a_matrice_giornaliera(t, v):
    """Serie (ora locale, valore) -> DataFrame giorni x 96.
    Cambio ora: i quarti doppi (ottobre) vengono mediati, quelli mancanti (marzo) interpolati."""
    d = pd.DataFrame({"data": t.dt.normalize().values, "slot": (t.dt.hour * 4 + t.dt.minute // 15).values,
                      "v": v.values}).dropna()
    m = d.pivot_table(index="data", columns="slot", values="v", aggfunc="mean").reindex(columns=range(Q_GIORNO))
    return m.interpolate(axis=1, limit_direction="both").sort_index()


def _numero(v):
    """Numeri scritti come 117,92 / 1.234,5 / 117.92 -> float."""
    if pd.api.types.is_numeric_dtype(v):
        return v.astype(float)
    s = v.astype(str).str.strip()
    virgola = s.str.contains(",", regex=False)
    s = s.where(~virgola, s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    return pd.to_numeric(s, errors="coerce")


def _minuti(x):
    if hasattr(x, "hour"):
        return x.hour * 60 + x.minute
    s = str(x).strip()
    return int(s[:2]) * 60 + int(s[3:5]) if ":" in s[:3] else np.nan


# #####################################################################################
#  2. CONSUMI - lettura del file del cliente
# #####################################################################################
def _serie_da_foglio(raw):
    """Riconosce il formato del foglio e restituisce (data-ora, kWh) oppure None.
    Formato A - export distributore: colonne 'Da data' | 'Da ora' | 'Val.profilo'.
    Formato B - tabella semplice: data-ora | valore  oppure  data | ora | valore."""
    raw = raw.dropna(axis=1, how="all").dropna(axis=0, how="all")
    if raw.empty:
        return None
    # formato A
    for i in range(min(15, len(raw))):
        riga = raw.iloc[i].astype(str).str.strip().str.lower()
        hit = np.where(riga.str.contains(r"val\.?\s?profilo", regex=True))[0]
        if len(hit):
            j = hit[0]
            df = raw.iloc[i + 1:, [j - 2, j - 1, j]].dropna()
            giorno = pd.to_datetime(df.iloc[:, 0], dayfirst=True, errors="coerce").dt.normalize()
            t = giorno + pd.to_timedelta(df.iloc[:, 1].map(_minuti), unit="m")
            return t, _numero(df.iloc[:, 2])
    # formato B: prima riga in cui la prima colonna è una data
    for i in range(min(20, len(raw))):
        if pd.notna(pd.to_datetime(raw.iat[i, 0], dayfirst=True, errors="coerce")) and \
                not isinstance(raw.iat[i, 0], (int, float, np.number)):
            df = raw.iloc[i:]
            c0 = pd.to_datetime(df.iloc[:, 0], dayfirst=True, errors="coerce")
            if df.shape[1] >= 3 and df.iloc[:, 1].map(_minuti).notna().mean() > 0.9:
                t = c0.dt.normalize() + pd.to_timedelta(df.iloc[:, 1].map(_minuti), unit="m")
                return t, _numero(df.iloc[:, 2])
            return c0, _numero(df.iloc[:, 1])
    return None


def leggi_consumi(path):
    """File del cliente -> DataFrame giorni x 96 [kWh per quarto d'ora], somma di tutti i POD."""
    print(f"\n[1] CONSUMI - {path}")
    if not os.path.exists(path):
        sys.exit(f"   File consumi '{path}' non trovato: controlla FILE_CONSUMI nei parametri.")
    if path.lower().endswith((".xlsx", ".xls")):
        fogli = pd.read_excel(path, sheet_name=None, header=None)
    else:
        fogli = {os.path.basename(path): pd.read_csv(path, sep=None, engine="python", header=None)}
    per_pod = {}
    for nome, raw in fogli.items():
        s = _serie_da_foglio(raw)
        if s is None:
            print(f"   foglio '{nome}': nessuna serie di consumi riconosciuta, ignorato")
            continue
        t, v = s
        ok = t.notna() & v.notna()
        t, v = t[ok], v[ok]
        passo = t.sort_values().diff().dt.total_seconds().median() / 60
        if UNITA_CONSUMI == "kW":
            v = v * passo / 60
        if passo >= 59:                                   # dati orari -> 4 quarti uguali
            t = pd.concat([t + pd.Timedelta(minutes=15 * k) for k in range(4)])
            v = pd.concat([v / 4] * 4)
        m = a_matrice_giornaliera(t, v)
        pod = nome.rsplit("_", 1)[0] if "_" in nome else nome
        per_pod.setdefault(pod, []).append(m)
        print(f"   {nome:<26} {m.index.min():%d/%m/%Y} -> {m.index.max():%d/%m/%Y}  {len(m):>3} giorni  "
              f"{m.values.sum() / 1000:8.1f} MWh  (passo {passo:.0f}')")
    if not per_pod:
        sys.exit("   Nessun consumo letto: il file deve contenere 'Val.profilo' oppure data-ora | kWh.")
    pod = {p: pd.concat(l).groupby(level=0).mean() for p, l in per_pod.items()}
    comuni = None
    for m in pod.values():
        comuni = m.index if comuni is None else comuni.intersection(m.index)
    for p, m in pod.items():
        if len(m.index.difference(comuni)):
            print(f"   ! POD {p}: {len(m.index.difference(comuni))} giorni non presenti negli altri POD, esclusi")
    tot = sum(m.loc[comuni] for m in pod.values()).clip(lower=0)
    print(f"   Totale {len(pod)} POD: {tot.index.min():%d/%m/%Y} -> {tot.index.max():%d/%m/%Y}, {len(tot)} giorni, "
          f"{tot.values.sum() / 1000:.1f} MWh, picco {tot.values.max() / DT:.1f} kW")
    if len(tot) < 365:
        print("   ! Meno di un anno di dati: il bootstrap coprirà i periodi mancanti con i giorni più vicini.")
    return tot


# #####################################################################################
#  3. BOOTSTRAP - dai consumi storici a 20 anni di consumi
# #####################################################################################
# Ogni giorno dei 20 anni simulati viene costruito copiando per intero (96 quarti d'ora) un
# giorno storico estratto a caso tra quelli:
#   - dello stesso tipo (feriale / sabato / domenica-festivo, festività italiane incluse)
#   - entro +-FINESTRA_BOOTSTRAP_GIORNI dallo stesso giorno dell'anno (stessa stagione)
# Così si conservano la forma della giornata e la stagionalità, ma ogni anno è diverso.
# Poi si applica la crescita lineare: anno k (1..VITA_UTILE) = storico x (1 + k x CRESCITA_CONSUMI).
# Con MODALITA_CRESCITA_CONSUMI si sceglie tra aumento costante, crescita lineare o aumenti a scalini (fattori_consumi).
def fattori_consumi(n):
    """Fattore moltiplicativo dei consumi del cliente per ognuno degli n anni (MODALITA_CRESCITA_CONSUMI)."""
    m = str(MODALITA_CRESCITA_CONSUMI).strip().lower()
    if m == "costante":
        return np.full(n, 1 + AUMENTO_CONSUMI)
    if m == "lineare":
        return 1 + CRESCITA_CONSUMI * np.arange(1, n + 1)
    if m == "scalini":
        f = np.ones(n)
        for anno, aumento in SCALINI_CONSUMI:
            f[max(int(anno), 1) - 1:] += aumento
        return f
    sys.exit(f"MODALITA_CRESCITA_CONSUMI = '{MODALITA_CRESCITA_CONSUMI}' non valida: usare 'costante', 'lineare' o 'scalini'.")


def descrizione_crescita():
    """Frase che descrive come sono stati aumentati i consumi (per stampa e relazione)."""
    m = str(MODALITA_CRESCITA_CONSUMI).strip().lower()
    if m == "costante":
        return f"consumi del cliente aumentati del {AUMENTO_CONSUMI * 100:.0f}% per tutto l'orizzonte"
    if m == "lineare":
        return f"crescita lineare dei consumi del {_it(CRESCITA_CONSUMI * 100, 1)}% all'anno"
    cum, passi = 0.0, []
    for y, a in sorted(SCALINI_CONSUMI):
        cum += a
        passi.append(f"+{_it(cum * 100, 0)}% dal {int(y)}° anno")
    return f"consumi aumentati a scalini ({', '.join(passi)})"


def bootstrap_consumi(storico):
    print(f"\n[2] BOOTSTRAP - {VITA_UTILE} anni di consumi dal {ANNO_INIZIO}")
    giorni = calendario()
    rng = np.random.default_rng(SEED)
    idx = abbina_giorni(giorni, storico.index, rng, FINESTRA_BOOTSTRAP_GIORNI)
    fattore = fattori_consumi(VITA_UTILE)
    consumi = (storico.values[idx] * np.repeat(fattore, GIORNI_ANNO)[:, None]).ravel()
    annui = consumi.reshape(VITA_UTILE, Q_ANNO).sum(axis=1) / 1000
    print(f"   {descrizione_crescita().capitalize()}: {annui[0]:.1f} MWh nel {ANNO_INIZIO} -> "
          f"{annui[-1]:.1f} MWh nel {ANNO_INIZIO + VITA_UTILE - 1}")
    if ESPORTA_CONSUMI_20ANNI:
        t = np.repeat(giorni.values, Q_GIORNO) + np.tile(np.arange(Q_GIORNO) * np.timedelta64(15, "m"), len(giorni))
        f = os.path.join(CARTELLA_OUTPUT, "consumi_bootstrap_20anni.csv")
        pd.DataFrame({"datetime": t, "consumo_kWh": consumi}).to_csv(
            f, sep=";", decimal=",", index=False, float_format="%.4f", date_format="%Y-%m-%d %H:%M")
        print(f"   Salvato {f}")
    return consumi, giorni


# #####################################################################################
#  4. PREZZI - file GME (Dati storici MGP)
# #####################################################################################
# Il foglio "Prezzi" del file GME ha: Data (AAAAMMGG) | Ora | Periodo | PUN INDEX GME | zone...
# Periodo = quarto d'ora del giorno (1..96; 92 e 100 nei giorni del cambio ora). Nei file più vecchi
# c'è solo l'Ora (prezzo orario, ripetuto sui 4 quarti). Prezzi in €/MWh.
def leggi_prezzi(path):
    print(f"\n[3] PREZZI - {path}")
    if not os.path.exists(path):
        sys.exit(f"   File prezzi '{path}' non trovato: controlla FILE_PREZZI nei parametri.")
    xl = pd.ExcelFile(path)
    foglio = next((s for s in xl.sheet_names if "prezzi" in s.lower()), xl.sheet_names[0])
    df = pd.read_excel(xl, foglio)
    df.columns = [str(c).split("\n")[0].strip() for c in df.columns]

    def colonna(test, cosa):
        c = next((c for c in df.columns if test(c.upper())), None)
        if c is None:
            sys.exit(f"   Nel foglio '{foglio}' non trovo la colonna {cosa}. Colonne presenti: {list(df.columns)}")
        return c
    c_data = colonna(lambda c: c.startswith("DATA"), "Data")
    c_ora = colonna(lambda c: c.startswith("ORA"), "Ora")
    c_per = next((c for c in df.columns if c.upper().startswith("PERIODO")), None)
    c_pun = colonna(lambda c: "PUN" in c, "PUN")
    c_zona = colonna(lambda c: c == ZONA_MERCATO.upper(), f"della zona '{ZONA_MERCATO}'")

    # minuti trascorsi dalla mezzanotte -> ora locale (gestisce i giorni da 23 e 25 ore)
    mezzanotte = pd.to_datetime(df[c_data].astype(str).str[:8], format="%Y%m%d").dt.tz_localize("Europe/Rome")
    ora = pd.to_numeric(df[c_ora], errors="coerce")
    per = pd.to_numeric(df[c_per], errors="coerce") if c_per else None
    if per is not None and per.max() > 25:
        minuti, orario = (per - 1) * 15, False             # quartorario (dal 1/10/2025 o rielaborato)
    elif per is not None and per.max() <= 4:
        minuti, orario = (ora - 1) * 60 + (per - 1) * 15, False
    else:
        minuti, orario = (ora - 1) * 60, True
    t = (mezzanotte + pd.to_timedelta(minuti, unit="m")).dt.tz_convert("Europe/Rome").dt.tz_localize(None)

    matrici = {}
    for lato, col in [("vendita", c_zona), ("acquisto", c_pun)]:
        s = pd.Series(_numero(df[col]).values / 1000, index=t).groupby(level=0).mean().sort_index()  # €/kWh
        if orario:
            s = s.resample("15min").ffill(limit=3)
        m = a_matrice_giornaliera(s.index.to_series(), pd.Series(s.values, index=s.index))
        m = m[m.notna().all(axis=1)].iloc[-GIORNI_ANNO:]
        matrici[lato] = m
        print(f"   {lato:<8} ({col}): {m.index.min():%d/%m/%Y} -> {m.index.max():%d/%m/%Y}, {len(m)} giorni, "
              f"media {m.values.mean() * 1000:.1f} €/MWh, min {m.values.min() * 1000:.1f}, max {m.values.max() * 1000:.1f}")
    return matrici["vendita"], matrici["acquisto"]


def prezzi_scenario(m_vendita, m_acquisto, giorni, n_anni=None):
    """Prezzi storici -> prezzi dei giorni simulati [€/kWh] per vendita e acquisto (n_anni = anni simulati).
    Ogni giorno simulato usa il giorno storico dello stesso tipo più vicino nel calendario."""
    n_anni = n_anni or VITA_UTILE
    q_anno = len(giorni) * Q_GIORNO // n_anni
    rif = m_vendita.index.intersection(m_acquisto.index)
    idx = abbina_giorni(giorni, rif)
    pz = m_vendita.loc[rif].values[idx].ravel()
    pun = m_acquisto.loc[rif].values[idx].ravel()
    if PREZZO_MEDIO_ANNO1_EUR_MWH:
        k = PREZZO_MEDIO_ANNO1_EUR_MWH / 1000 / pz[:q_anno].mean()
        pz, pun = pz * k, pun * k
    anno = np.repeat(np.arange(n_anni), q_anno)
    c = COMPONENTI_ACQUISTO
    altre = sum(v for k, v in c.items() if k != "perdite_rete")
    p_acq = (pun * (1 + c.get("perdite_rete", 0)) + altre) * (1 + VARIAZIONE_PREZZO_ACQUISTO) ** anno
    p_ven = np.clip(pz - COSTI_VENDITA_EUR_KWH, 0, None) * (1 + VARIAZIONE_PREZZO_VENDITA) ** anno
    print(f"   Acquisto = PUN x {1 + c.get('perdite_rete', 0):.2f} + {altre:.4f} €/kWh -> anno 1 medio "
          f"{p_acq[:q_anno].mean():.4f} €/kWh;  vendita anno 1 media {p_ven[:q_anno].mean():.4f} €/kWh")
    return p_acq, p_ven


# #####################################################################################
#  5. FOTOVOLTAICO - indirizzo -> coordinate -> PVGIS
# #####################################################################################
UA = {"User-Agent": "simulatore-fv-bess/2.0 (analisi tecnica impianti FV)"}


def trova_sito():
    """Coordinate del sito: LAT e LON se indicati, altrimenti ricerca di INDIRIZZO su OpenStreetMap (nessuna domanda).
    Se l'indirizzo non viene trovato il programma si ferma con un messaggio."""
    print("\n[4] SITO")
    indirizzo = (INDIRIZZO or "").strip()
    if LAT is not None and LON is not None:
        lat, lon = float(LAT), float(LON)
        if not (35.0 <= lat <= 48.0 and 6.0 <= lon <= 19.5):
            print(f"   ! Attenzione: {lat:.4f}, {lon:.4f} non sembra in Italia (controllare LAT/LON e il loro ordine).")
        print(f"   Coordinate da parametri: {lat:.5f}, {lon:.5f}"
              f"   mappa: https://www.openstreetmap.org/?mlat={lat:.5f}&mlon={lon:.5f}#map=16/{lat:.5f}/{lon:.5f}")
        return lat, lon, indirizzo or f"{lat:.5f} N, {lon:.5f} E"
    if (LAT is None) != (LON is None):
        sys.exit("   STOP: indicare sia LAT sia LON (oppure nessuno dei due per usare l'indirizzo).")
    if not indirizzo:
        sys.exit("   STOP: INDIRIZZO vuoto e LAT/LON non indicati. Compilare INDIRIZZO oppure LAT e LON nella sezione 1.2.")
    import re
    import requests
    # tentativi: indirizzo completo, poi senza le parti composte solo da numeri (civico) e senza 'Località'
    parti = [p.strip() for p in indirizzo.split(",") if p.strip()]
    ridotto = ", ".join(p for p in parti if not re.fullmatch(r"\d+[a-zA-Z/]*", p))
    ridotto = re.sub(r"^(Località|Loc\.|Frazione|Fraz\.)\s+", "", ridotto, flags=re.I)
    tentativi = list(dict.fromkeys([indirizzo, ridotto]))
    for n, q in enumerate(tentativi):
        try:
            r = requests.get("https://nominatim.openstreetmap.org/search", headers=UA, timeout=20,
                             params=dict(q=q, format="jsonv2", addressdetails=1, limit=1, countrycodes="it"))
            r.raise_for_status()
            risultati = r.json()
            time.sleep(1)                                # regola d'uso di Nominatim: 1 richiesta al secondo
        except Exception as e:
            sys.exit(f"   STOP: ricerca dell'indirizzo non riuscita ({e}).\n"
                     "   Inserire le coordinate del sito in LAT e LON (sezione 1.2) e rilanciare.")
        if risultati:
            ris = risultati[0]
            lat, lon = float(ris["lat"]), float(ris["lon"])
            print(f"   Indirizzo trovato{' (ricerca semplificata: ' + q + ')' if n else ''}: {ris['display_name']}")
            print(f"   Coordinate: {lat:.5f}, {lon:.5f}   "
                  f"mappa: https://www.openstreetmap.org/?mlat={lat:.5f}&mlon={lon:.5f}#map=16/{lat:.5f}/{lon:.5f}")
            print("   (se il punto non è quello giusto, inserire le coordinate corrette in LAT e LON)")
            return lat, lon, indirizzo
    sys.exit(f"   STOP: indirizzo '{indirizzo}' non trovato su OpenStreetMap.\n"
             "   Inserire le coordinate del sito in LAT e LON (sezione 1.2, gradi decimali, es. LAT = 43.2901, "
             "LON = 11.9712) e rilanciare.")


def _chiave_cache(lat, lon, f):
    return f"{lat:.4f}|{lon:.4f}|{f['inclinazione']}|{f['azimut']}|{PERDITE_SISTEMA_PCT}|{MONTAGGIO}"


def _scarica_pvgis(lat, lon, f):
    """Serie oraria PVGIS 2005-2023 per 1 kWp con l'esposizione della falda (potenza P in W, ora UTC)."""
    import requests
    p = dict(lat=round(lat, 5), lon=round(lon, 5), peakpower=1, loss=PERDITE_SISTEMA_PCT, pvcalculation=1,
             startyear=2005, endyear=2023, raddatabase="PVGIS-SARAH3", mountingplace=MONTAGGIO,
             usehorizon=1, pvtechchoice="crystSi", outputformat="json")
    if f["inclinazione"] is None:
        p["optimalangles"] = 1
    else:
        p["angle"], p["aspect"] = f["inclinazione"], f["azimut"]
    print(f"   Download PVGIS '{f['nome']}' ...")
    r = requests.get("https://re.jrc.ec.europa.eu/api/v5_3/seriescalc", params=p, timeout=180)
    if r.status_code != 200:
        raise RuntimeError(f"PVGIS HTTP {r.status_code}: {r.text[:300]}")
    ore = r.json()["outputs"]["hourly"]
    return [h["time"] for h in ore], [h["P"] for h in ore]


def pvgis_a_quartorario(tempi, P_W):
    """Serie oraria PVGIS (W per kWp, UTC) -> {anno: array 365 x 96 di potenza media in kW per kWp}, ora locale.
    Interpolazione lineare tra i centri delle ore, poi riscalatura per conservare l'energia di ogni giorno."""
    t = pd.to_datetime(pd.Series(tempi), format="%Y%m%d:%H%M").dt.floor("h")
    s = pd.Series(np.asarray(P_W, float) / 1000, index=t.values)
    s = s[~s.index.duplicated()]
    s = s.reindex(pd.date_range(s.index.min(), s.index.max(), freq="h")).fillna(0.0)
    tq = pd.date_range(s.index[0], s.index[-1] + pd.Timedelta(minutes=45), freq="15min")
    q = np.interp((tq + pd.Timedelta(seconds=450)).asi8.astype(float),
                  (s.index + pd.Timedelta(minutes=30)).asi8.astype(float), s.values)
    h = np.repeat(s.values, 4)
    q = np.where(h > 0, np.clip(q, 0, None), 0.0)
    g = tq.normalize().values
    eq = pd.Series(q).groupby(g).transform("sum").values
    eh = pd.Series(h).groupby(g).transform("sum").values
    q = q * np.divide(eh, eq, out=np.ones_like(eq), where=eq > 0)
    loc = tq.tz_localize("UTC").tz_convert("Europe/Rome").tz_localize(None)
    m = a_matrice_giornaliera(loc.to_series(), pd.Series(q, index=loc)).fillna(0.0)
    anni = {}
    for y, gy in m.groupby(m.index.year):
        gy = gy[~((gy.index.month == 2) & (gy.index.day == 29))]
        if len(gy) == GIORNI_ANNO:
            anni[int(y)] = gy.values
    return anni


def produzione_per_kwp(lat, lon):
    """Somma delle falde pesata sulle quote -> {anno meteo: array 365 x 96 [kW per kWp]}."""
    print("\n[5] FOTOVOLTAICO - PVGIS")
    cache_file = os.path.join(CARTELLA_OUTPUT, "pvgis_cache.json")
    cache = json.load(open(cache_file)) if os.path.exists(cache_file) else {}
    tot_quote = sum(f["quota"] for f in FALDE)
    anni = None
    for f in FALDE:
        k = _chiave_cache(lat, lon, f)
        if k not in cache:
            try:
                cache[k] = dict(zip(["time", "P"], _scarica_pvgis(lat, lon, f)))
            except Exception as e:
                sys.exit(f"   PVGIS non raggiungibile ({e}). Serve una connessione internet.")
            json.dump(cache, open(cache_file, "w"))
        a = pvgis_a_quartorario(cache[k]["time"], cache[k]["P"])
        w = f["quota"] / tot_quote
        anni = {y: v * w for y, v in a.items()} if anni is None else {y: anni[y] + a[y] * w for y in anni if y in a}
        print(f"   {f['nome']:<14} quota {w:5.0%}  inclinazione {f['inclinazione']}  azimut {f['azimut']:>4}  "
              f"-> {np.mean([v.sum() * DT for v in a.values()]):.0f} kWh/kWp")
    prod = [v.sum() * DT for v in anni.values()]
    print(f"   Impianto: {np.mean(prod):.0f} kWh/kWp medi (anni {min(anni)}-{max(anni)}: min {min(prod):.0f}, max {max(prod):.0f})")
    return anni


def produzione_scenario(anni_meteo):
    """Produzione dei 20 anni [kWh per kWp per quarto d'ora] con degrado dei moduli.
    Il clipping degli inverter NON è applicato qui ma nella simulazione (sezione 6), perché con BESS in DC
    l'energia oltre la potenza dell'inverter può essere recuperata in batteria."""
    rng = np.random.default_rng(SEED + 1)
    chiavi = sorted(anni_meteo)
    blocchi, usati = [], []
    for y in range(VITA_UTILE):
        if METEO == "medio":
            p, nome = np.mean([anni_meteo[a] for a in chiavi], axis=0), "medio"
        else:
            nome = chiavi[rng.integers(len(chiavi))]
            p = anni_meteo[nome]
        blocchi.append(p * DT * (1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * y))
        usati.append(nome)
    print(f"   Anni meteo usati per i {VITA_UTILE} anni simulati: {usati}")
    return np.concatenate(blocchi).ravel()


def produzione_anno_cliente(anni_meteo, giorni):
    """Produzione per kWp sui giorni del file del cliente [kWh per kWp per quarto d'ora].
    Si usa l'anno meteo PVGIS RAPPRESENTATIVO: quello con producibilità annua più vicina alla media 2005-2023
    (giornate serene e nuvolose reali, totale tipico). Degrado del solo primo anno."""
    prod = {a: v.sum() * DT for a, v in anni_meteo.items()}
    media = np.mean(list(prod.values()))
    anno = min(prod, key=lambda a: abs(prod[a] - media))
    p = anni_meteo[anno][giorno_anno(giorni)]                       # stesso giorno dell'anno (29/2 = 28/2)
    print(f"   Anno cliente: meteo PVGIS {anno} (producibilità {prod[anno]:.0f} kWh/kWp, media {media:.0f})")
    return (p * DT * (1 - DEGRADO_FV_PRIMO_ANNO)).ravel(), anno


# #####################################################################################
#  6. SIMULAZIONE ENERGETICA (passo 15 minuti)
# #####################################################################################
# Strategia: massimo autoconsumo.
#   1. il FV alimenta prima i carichi (autoconsumo diretto)
#   2. il surplus carica il BESS (limiti di potenza e di SoC massimo), il resto va in rete
#   3. il deficit viene coperto dal BESS (fino al SoC minimo), il resto si preleva dalla rete
# Ogni giorno si aggiorna la capacità residua (SoH):
#   SoH = curva della scheda tecnica (cicli equivalenti) - degrado di calendario
# Ciclo equivalente = energia scaricata dalle celle / capacità nominale.
#
# Accoppiamento del BESS (ACCOPPIAMENTO_BESS):
#   'AC'  moduli -> inverter FV (limite = clipping, energia persa) -> carichi / BESS (proprio PCS) / rete.
#         Rendimento di carica e scarica = radice di RENDIMENTO_ROUND_TRIP (AC-AC).
#   'DC'  moduli -> [BESS lato DC] -> inverter ibrido -> carichi / rete.
#         - l'energia oltre la potenza dell'inverter va prima in batteria (clipping recuperato)
#         - la carica dal surplus non passa dall'inverter (una conversione in meno)
#         - la scarica esce dall'inverter: FV + scarica BESS <= potenza inverter
#         Rendimento della sola batteria = radice di RENDIMENTO_ROUND_TRIP / RENDIMENTO_INVERTER.
#         Con RISERVA_CLIPPING_DC la carica dal surplus lascia libero lo spazio per il clipping
#         ancora atteso nella giornata ('riserva', calcolata in simula).
# Arbitraggio (ARBITRAGGIO = True, solo 'AC'): nei quarti d'ora economici il BESS si carica anche dalla rete (dopo il
# surplus FV, fino a ARBITRAGGIO_QUOTA_CAPACITA della capacità utile); nei quarti cari quell'energia copre i consumi
# prima di quella del FV. Le due energie sono contate separatamente: l'energia d'arbitraggio non è immessa in rete,
# non è condivisa, non riceve il premio e non conta nell'autoconsumo (piano dei quarti d'ora in piano_arbitraggio).
# Tutte le energie sono in kWh per quarto d'ora; 'carica' è l'energia sottratta al FV per caricare il BESS.
@njit(cache=True)
def _bilancio(pv_lordo, carico, E_nom, P_bess, P_inv, dc, eta_inv, riserva, soc_min, soc_max, eta_c, eta_s, autoscarica,
              cal_passo, cicli_x, cicli_soh, soh_fine, sostituisci, lim_imm, arb_c, arb_s, quota_arb):
    # arb_c / arb_s = 1 nei quarti d'ora in cui l'arbitraggio carica dalla rete / scarica verso i consumi (tutti 0 = niente
    # arbitraggio); in 'AC' con arbitraggio 'riserva' è il surplus FV atteso nel resto della giornata (spazio da lasciargli). La batteria è contata in due "contenitori" che condividono capacità, potenza e degrado:
    # E = energia del fotovoltaico (comprende il minimo SOC_MIN), Ea = energia comprata dalla rete per l'arbitraggio.
    n = pv_lordo.shape[0]
    diretto = np.zeros(n); carica = np.zeros(n); scarica = np.zeros(n); clipping = np.zeros(n)
    prelievo = np.zeros(n); immissione = np.zeros(n); tagliata = np.zeros(n); soc = np.zeros(n)
    carica_rete = np.zeros(n); scarica_arb = np.zeros(n)
    soh_g = np.zeros(n // 96); cicli_g = np.zeros(n // 96); sost_g = np.zeros(n // 96)
    cicli, cicli_tot, eta_cal, cap = 0.0, 0.0, 0, E_nom
    E = 0.5 * E_nom
    Ea = 0.0
    E_max, E_min = soc_max * cap, soc_min * cap
    for k in range(n):
        if k % 96 == 0:                                   # aggiornamento giornaliero del degrado
            g = k // 96
            soh = np.interp(cicli, cicli_x, cicli_soh) - cal_passo * eta_cal
            if sostituisci and soh <= soh_fine:
                sost_g[g] = 1.0
                cicli, eta_cal, soh = 0.0, 0, 1.0
            soh = max(soh, 0.0)
            cap = E_nom * soh
            E_max, E_min = soc_max * cap, soc_min * cap
            if E + Ea > E_max:                            # capacità ridotta: si toglie prima l'energia d'arbitraggio
                Ea = max(E_max - E, 0.0)
                E = min(E, E_max)
            soh_g[g], cicli_g[g] = soh, cicli_tot

        # produzione che esce dall'inverter (limitata dalla sua potenza)
        pv_ac = min(pv_lordo[k], P_inv)
        oltre_dc = (pv_lordo[k] - pv_ac) / eta_inv if dc else 0.0   # energia DC che l'inverter non lascia passare
        if not dc:
            clipping[k] = pv_lordo[k] - pv_ac

        d = min(pv_ac, carico[k])
        diretto[k] = d
        surplus, deficit = pv_ac - d, carico[k] - d

        # carica
        c_max = min(P_bess, max((E_max - E - Ea) / eta_c, 0.0))   # energia ai morsetti che la batteria può ancora accettare
        if dc:
            c1 = min(oltre_dc, c_max)                         # prima l'energia che andrebbe tagliata
            spazio_libero = c_max - c1 - riserva[k]           # spazio da lasciare al clipping dei quarti successivi
            c2 = min(surplus / eta_inv, max(spazio_libero, 0.0))   # poi il surplus, prima dell'inverter
            E += (c1 + c2) * eta_c
            carica[k] = c1 + c2
            clipping[k] = (oltre_dc - c1) * eta_inv
            e = surplus - c2 * eta_inv
        else:
            c = min(surplus, c_max)
            E += c * eta_c
            carica[k] = c
            e = surplus - c
            if arb_c[k] > 0.0:                                # arbitraggio: carica dalla rete con lo spazio rimasto
                cr = min(P_bess - c, max((E_max - E - Ea) / eta_c - riserva[k], 0.0),
                         max((quota_arb * (E_max - E_min) - Ea) / eta_c, 0.0))
                if cr > 0.0:
                    Ea += cr * eta_c
                    carica_rete[k] = cr
        if lim_imm >= 0.0 and e > lim_imm:
            tagliata[k] = e - lim_imm
            e = lim_imm
        immissione[k] = e

        # scarica
        if deficit > 0.0:
            p_libera = P_bess
            if arb_s[k] > 0.0 and Ea > 0.0:                   # arbitraggio: nei quarti cari prima l'energia comprata
                sa = min(deficit, P_bess, Ea * eta_s)
                Ea -= sa / eta_s
                cicli += sa / eta_s / E_nom
                cicli_tot += sa / eta_s / E_nom
                scarica_arb[k] = sa
                deficit -= sa
                p_libera = P_bess - sa
            disponibile = max((E - E_min) * eta_s, 0.0)      # energia ai morsetti che la batteria può dare
            if dc:
                s_dc = min(deficit / eta_inv, P_bess, disponibile, max(P_inv - pv_ac, 0.0) / eta_inv)
                s = s_dc * eta_inv
                E -= s_dc / eta_s
                cicli += s_dc / eta_s / E_nom
                cicli_tot += s_dc / eta_s / E_nom
            else:
                s = min(deficit, p_libera, disponibile)
                E -= s / eta_s
                cicli += s / eta_s / E_nom
                cicli_tot += s / eta_s / E_nom
            scarica[k] = s
            prelievo[k] = deficit - s
        E = max(E * (1.0 - autoscarica), 0.0)
        Ea = max(Ea * (1.0 - autoscarica), 0.0)
        soc[k] = (E + Ea) / cap if cap > 0.0 else 0.0
        eta_cal += 1
    return (diretto, carica, scarica, prelievo, immissione, tagliata, clipping, soc, soh_g, cicli_g, sost_g,
            carica_rete, scarica_arb)


def arbitraggio_attivo():
    """True se l'arbitraggio è richiesto e possibile (BESS presente e in AC)."""
    return bool(ARBITRAGGIO) and CON_BESS and str(ACCOPPIAMENTO_BESS).strip().upper() == "AC"


def piano_arbitraggio(p_acq):
    """Quarti d'ora di carica dalla rete (arb_c) e di scarica verso i consumi (arb_s), giorno per giorno, dai prezzi
    di acquisto del giorno (noti il giorno prima dal MGP). Carica: gli n quarti più economici, con n = quarti necessari
    a riempire la quota d'arbitraggio alla potenza del BESS. Scarica: i quarti con prezzo x rendimento round trip >=
    prezzo medio di carica + SPREAD_MINIMO_EUR_MWH. Giorni senza nessun quarto conveniente: nessun arbitraggio."""
    P = p_acq.reshape(-1, Q_GIORNO)
    eta_c = math.sqrt(RENDIMENTO_ROUND_TRIP)
    n_c = int(math.ceil(ARBITRAGGIO_QUOTA_CAPACITA * (SOC_MAX - SOC_MIN) / (C_RATE * DT * eta_c) - 1e-9))
    n_c = min(max(n_c, 1), Q_GIORNO // 2)
    idx = np.argsort(P, axis=1, kind="stable")[:, :n_c]
    costo_carica = np.take_along_axis(P, idx, axis=1).mean(axis=1)
    soglia = (costo_carica + SPREAD_MINIMO_EUR_MWH / 1000) / RENDIMENTO_ROUND_TRIP
    arb_s = P >= soglia[:, None]
    giorno_ok = arb_s.any(axis=1)
    arb_c = np.zeros_like(P, dtype=bool)
    np.put_along_axis(arb_c, idx, True, axis=1)
    arb_c &= giorno_ok[:, None]
    arb_s &= ~arb_c
    return arb_c.ravel().astype(float), arb_s.ravel().astype(float)


class Scenario:
    """Serie comuni a tutte le configurazioni (consumi, produzione per kWp, prezzi) di un'analisi.
    n_anni = anni simulati (VITA_UTILE per l'analisi a 20 anni, 1 per l'anno del cliente)."""
    def __init__(self, consumi, pv_kwp, p_acq, p_ven, giorni, n_anni, nome):
        self.consumi, self.pv_kwp, self.p_acq, self.p_ven, self.giorni = consumi, pv_kwp, p_acq, p_ven, giorni
        self.n_anni, self.nome = n_anni, nome
        self.q_anno = len(consumi) // n_anni                   # quarti d'ora per anno
        self.giorni_anno = self.q_anno // Q_GIORNO
        self.anni = np.arange(ANNO_INIZIO, ANNO_INIZIO + n_anni)
        self.piano_arb = None                                  # quarti d'ora di arbitraggio (calcolati alla prima simulazione)


def simula(sc, kwp, kwh):
    """Bilancio energetico di una configurazione -> serie quartorarie + aggregati annui.
    La potenza degli inverter è RAPPORTO_AC_DC x kWp (None = 1 x kWp) e vale per ogni configurazione della griglia."""
    lordo, carico = sc.pv_kwp * kwp, sc.consumi                      # produzione senza limite di inverter
    lim = LIMITE_IMMISSIONE_KW * DT if LIMITE_IMMISSIONE_KW else -1.0
    dc = ACCOPPIAMENTO_BESS.upper() == "DC"
    P_inv = (RAPPORTO_AC_DC or 1.0) * kwp * DT                       # limite inverter [kWh per quarto d'ora]
    if kwh <= 0:                                          # solo FV: calcolo vettoriale (AC e DC coincidono)
        pv = np.minimum(lordo, P_inv)
        diretto = np.minimum(pv, carico)
        imm = pv - diretto
        tag = np.clip(imm - lim, 0, None) if lim >= 0 else np.zeros_like(imm)
        z = np.zeros_like(pv)
        r = dict(diretto=diretto, carica=z, scarica=z, prelievo=carico - diretto, immissione=imm - tag,
                 tagliata=tag, clipping=lordo - pv, soc=None, soh_g=None, cicli_g=None, sost_g=None,
                 carica_rete=z, scarica_arb=z)
    else:
        eta = math.sqrt(RENDIMENTO_ROUND_TRIP)
        if dc:                                            # rendimento della sola batteria (senza conversione DC/AC)
            eta = min(eta / RENDIMENTO_INVERTER, 1.0)
        cx = np.array([c[0] for c in CURVA_DEGRADO_CICLI], float)
        cy = np.array([c[1] for c in CURVA_DEGRADO_CICLI], float)
        # riserva[k] = energia DC che l'inverter taglierà nei quarti d'ora successivi dello stesso giorno
        oltre = np.minimum(np.clip(lordo - P_inv, 0, None) / RENDIMENTO_INVERTER, kwh * C_RATE * DT).reshape(-1, Q_GIORNO)
        dopo = np.cumsum(oltre[:, ::-1], axis=1)[:, ::-1] - oltre                 # somma dei quarti successivi
        riserva = dopo.ravel() if (dc and RISERVA_CLIPPING_DC) else np.zeros_like(lordo)
        if arbitraggio_attivo() and not dc:              # piano di carica/scarica dai prezzi (uguale per tutte le taglie)
            if getattr(sc, "piano_arb", None) is None:
                sc.piano_arb = piano_arbitraggio(sc.p_acq)
            arb_c, arb_s = sc.piano_arb
            # il FV ha la precedenza: la carica dalla rete lascia libero lo spazio per il surplus FV atteso nel resto
            # della giornata (previsione della giornata considerata esatta, come per RISERVA_CLIPPING_DC)
            sur = np.minimum(np.clip(np.minimum(lordo, P_inv) - carico, 0, None), kwh * C_RATE * DT).reshape(-1, Q_GIORNO)
            riserva = (np.cumsum(sur[:, ::-1], axis=1)[:, ::-1] - sur).ravel()
        else:
            arb_c = arb_s = np.zeros_like(lordo)
        out = _bilancio(lordo, carico, float(kwh), float(kwh * C_RATE * DT), float(P_inv), dc, float(RENDIMENTO_INVERTER),
                        riserva,
                        SOC_MIN, SOC_MAX, eta, eta,
                        1 - (1 - AUTOSCARICA_MENSILE) ** (1 / (30 * Q_GIORNO)), DEGRADO_CALENDARIO_ANNUO / sc.q_anno,
                        cx, cy, SOH_FINE_VITA, SOSTITUZIONE_A_FINE_VITA, float(lim),
                        arb_c, arb_s, float(ARBITRAGGIO_QUOTA_CAPACITA))
        r = dict(zip(["diretto", "carica", "scarica", "prelievo", "immissione", "tagliata", "clipping", "soc",
                      "soh_g", "cicli_g", "sost_g", "carica_rete", "scarica_arb"], out))
    r.update(pv=lordo - r["clipping"], kwp=kwp, kwh=kwh)              # produzione utile (al netto del clipping)

    A = lambda x: x.reshape(sc.n_anni, sc.q_anno).sum(axis=1)
    a = pd.DataFrame({
        "anno": sc.anni,
        "consumo_kWh": A(carico), "produzione_kWh": A(r["pv"]),
        "autoconsumo_diretto_kWh": A(r["diretto"]), "autoconsumo_bess_kWh": A(r["scarica"]),
        "carica_bess_kWh": A(r["carica"]), "prelievo_kWh": A(r["prelievo"]),
        "immissione_kWh": A(r["immissione"]), "tagliata_kWh": A(r["tagliata"]), "clipping_kWh": A(r["clipping"]),
        # ricavi differenziali: quanto pagherei senza impianto e quanto pago con l'impianto
        "costo_energia_senza_impianto_EUR": A(carico * sc.p_acq),
        "costo_energia_con_impianto_EUR": A((r["prelievo"] + r["carica_rete"]) * sc.p_acq),
        "ricavi_immissione_EUR": A(r["immissione"] * sc.p_ven),
        # arbitraggio: energia comprata dalla rete per il BESS e restituita ai consumi nei quarti d'ora cari
        "carica_rete_arbitraggio_kWh": A(r["carica_rete"]), "scarica_arbitraggio_kWh": A(r["scarica_arb"]),
        "arbitraggio_EUR": A((r["scarica_arb"] - r["carica_rete"]) * sc.p_acq),
    })
    # minore spesa per l'energia dovuta al solo fotovoltaico (diretto + da BESS); l'arbitraggio è una voce a parte
    a["risparmio_bolletta_EUR"] = a.costo_energia_senza_impianto_EUR - a.costo_energia_con_impianto_EUR - a.arbitraggio_EUR
    a["autoconsumo_totale_kWh"] = a.autoconsumo_diretto_kWh + a.autoconsumo_bess_kWh
    # energia che l'impianto mette in rete (FV + scarica BESS) ed energia condivisa ora per ora con i consumi
    uscita = r["diretto"] + r["scarica"] + r["immissione"]
    # (i consumi già coperti dall'arbitraggio non sono più disponibili per la condivisione)
    r["condivisa_h"] = np.minimum(uscita.reshape(-1, 4).sum(axis=1), (carico - r["scarica_arb"]).reshape(-1, 4).sum(axis=1))
    Ah = lambda x: x.reshape(sc.n_anni, sc.q_anno // 4).sum(axis=1)
    a["energia_immessa_totale_kWh"] = A(uscita)
    a["energia_condivisa_kWh"] = Ah(r["condivisa_h"])
    a["premio_sociale_EUR"] = 0.0
    if str(CONFIGURAZIONE).strip().lower() == "distanza":
        # autoconsumo a distanza: tutta l'energia è venduta, la spesa per l'energia acquistata non cambia, il premio
        # sull'energia condivisa resta al produttore fino a QUOTA_PREMIO_PRODUTTORE dell'energia immessa
        a["autoconsumo_totale_kWh"] = a.energia_condivisa_kWh
        a["prelievo_kWh"] = a.consumo_kWh - a.energia_condivisa_kWh - a.scarica_arbitraggio_kWh   # consumi non coperti
        a["immissione_kWh"] = a.energia_immessa_totale_kWh - a.energia_condivisa_kWh  # immessa e non condivisa
        a["costo_energia_con_impianto_EUR"] = a.costo_energia_senza_impianto_EUR - a.arbitraggio_EUR
        a["risparmio_bolletta_EUR"] = 0.0
        a["ricavi_immissione_EUR"] = A(uscita * sc.p_ven)
        a["condivisa_premio_produttore_kWh"] = np.minimum(a.energia_condivisa_kWh,
                                                          QUOTA_PREMIO_PRODUTTORE * a.energia_immessa_totale_kWh)
        a["condivisa_premio_sociale_kWh"] = a.energia_condivisa_kWh - a.condivisa_premio_produttore_kWh
        a["premio_sociale_EUR"] = a.condivisa_premio_sociale_kWh * INCENTIVO_AUTOCONSUMO_EUR_KWH
    a["autoconsumo_pct"] = a.autoconsumo_totale_kWh / a.produzione_kWh.where(a.produzione_kWh > 0)
    a["autosufficienza_pct"] = a.autoconsumo_totale_kWh / a.consumo_kWh
    if str(CONFIGURAZIONE).strip().lower() == "distanza":
        a["incentivo_autoconsumo_EUR"] = (a.condivisa_premio_produttore_kWh * INCENTIVO_AUTOCONSUMO_EUR_KWH
                                          + a.energia_condivisa_kWh * CONTRIBUTO_ARERA_EUR_KWH)
    else:
        a["incentivo_autoconsumo_EUR"] = a.autoconsumo_totale_kWh * INCENTIVO_AUTOCONSUMO_EUR_KWH
    if r["soh_g"] is not None:
        a["sostituzioni_bess"] = r["sost_g"].reshape(sc.n_anni, sc.giorni_anno).sum(axis=1).astype(int)
        a["SoH_fine_anno"] = r["soh_g"].reshape(sc.n_anni, sc.giorni_anno)[:, -1]
        fine = np.append(r["cicli_g"].reshape(sc.n_anni, sc.giorni_anno)[1:, 0], r["cicli_g"][-1])
        a["cicli_equivalenti"] = np.diff(np.concatenate([[0], fine]))
    else:
        a["sostituzioni_bess"] = 0
    r["annuo"] = a
    return r


# #####################################################################################
#  7. VALUTAZIONE ECONOMICA
# #####################################################################################
# Si confrontano due situazioni: SENZA impianto (tutta l'energia comprata dalla rete) e CON impianto.
# Si contano solo le differenze tra le due (flussi differenziali), anno per anno (t = 1..VITA_UTILE).
#
# Anno 0:  -CAPEX = -(costo FV + costo BESS)  pagato tutto all'inizio
#          costo FV   = CAPEX_FV_FISSO + kWp x €/kWp letto sulla CAPEX_FV_CURVA (interpolata sulla taglia)
#          costo BESS = CAPEX_BESS_FISSO + kWh x CAPEX_BESS_EUR_KWH                     (0 se BESS = 0)
#
# Anno t:  flusso = RISPARMIO + RICAVI - OPEX - SOSTITUZIONI
#   RISPARMIO     = costo energia senza impianto - costo energia con impianto
#                 = somma(consumo x prezzo acquisto) - somma(prelievo dalla rete x prezzo acquisto)
#                   quarto d'ora per quarto d'ora: è il valore dell'energia autoconsumata (diretta + da BESS)
#   RICAVI        = somma(energia immessa x prezzo di vendita)            (ritiro dedicato a prezzo zonale)
#   INCENTIVO     = energia autoconsumata (diretta + da BESS) x INCENTIVO_AUTOCONSUMO_EUR_KWH   (si somma ai ricavi del flusso)
#   ARBITRAGGIO   = somma(scarica d'arbitraggio x prezzo acquisto) - somma(carica dalla rete x prezzo acquisto)
#                   (0 se ARBITRAGGIO = False; il RISPARMIO resta quello dovuto al solo fotovoltaico)
#   OPEX          = (OPEX_FV_EUR_KWP_ANNO x kWp + OPEX_BESS_PCT_CAPEX x costo BESS
#                   + ASSICURAZIONE_PCT_CAPEX x CAPEX) x (1 + INFLAZIONE_OPEX)^(t-1)
#   SOSTITUZIONI  = inverter:  COSTO_INVERTER_EUR_KWP x kWp nell'anno ANNO_SOSTITUZIONE_INVERTER (None = mai)
#                   batteria:  kWh x COSTO_SOSTITUZIONE_BESS_EUR_KWH x (1 - CALO_PREZZO_BESS_ANNUO)^t
#                              nell'anno in cui il SoH scende a SOH_FINE_VITA (vedi sezione 6)
#   con SOSTITUZIONE_INVERTER_PCT_CAPEX il costo dell'inverter è quella percentuale del CAPEX FV
#   CONFIGURAZIONE = 'distanza' (autoconsumo a distanza): RISPARMIO = 0; RICAVI = tutta l'energia immessa x prezzo di vendita;
#   INCENTIVO = premio sull'energia condivisa fino a QUOTA_PREMIO_PRODUTTORE dell'energia immessa; il premio sulla parte
#   eccedente (finalità sociali) è calcolato a parte (premio_sociale_EUR) e non entra nel flusso
def capex(kwp, kwh):
    eur_kwp = float(np.interp(kwp, [c[0] for c in CAPEX_FV_CURVA], [c[1] for c in CAPEX_FV_CURVA]))
    c_fv = CAPEX_FV_FISSO + kwp * eur_kwp if kwp > 0 else 0.0
    c_bess = CAPEX_BESS_FISSO + kwh * CAPEX_BESS_EUR_KWH if kwh > 0 else 0.0
    return c_fv, c_bess


def payback(flussi):
    cum = np.cumsum(flussi)
    for t in range(1, len(flussi)):
        if cum[t] >= 0 and flussi[t] > 0:
            return t - 1 + (-cum[t - 1]) / flussi[t]
    return float("nan")


def valuta(r):
    kwp, kwh = r["kwp"], r["kwh"]
    a = r["annuo"].copy()
    y = np.arange(1, len(a) + 1)
    c_fv, c_bess = capex(kwp, kwh)
    cap = c_fv + c_bess
    a["opex_EUR"] = -(kwp * OPEX_FV_EUR_KWP_ANNO + c_bess * OPEX_BESS_PCT_CAPEX + cap * ASSICURAZIONE_PCT_CAPEX) \
        * (1 + INFLAZIONE_OPEX) ** (y - 1)
    costo_inv = SOSTITUZIONE_INVERTER_PCT_CAPEX * c_fv if SOSTITUZIONE_INVERTER_PCT_CAPEX is not None else kwp * COSTO_INVERTER_EUR_KWP
    a["sost_inverter_EUR"] = np.where((y == (ANNO_SOSTITUZIONE_INVERTER or 0)) & (kwp > 0), -costo_inv, 0.0)
    a["sost_bess_EUR"] = -a.sostituzioni_bess * kwh * COSTO_SOSTITUZIONE_BESS_EUR_KWH * (1 - CALO_PREZZO_BESS_ANNUO) ** y
    a["flusso_EUR"] = (a.risparmio_bolletta_EUR + a.ricavi_immissione_EUR + a.incentivo_autoconsumo_EUR
                       + a.arbitraggio_EUR + a.opex_EUR + a.sost_inverter_EUR + a.sost_bess_EUR)
    sconto = (1 + TASSO_ATTUALIZZAZIONE) ** -y
    a["flusso_attualizzato_EUR"] = a.flusso_EUR * sconto
    f = np.concatenate([[-cap], a.flusso_EUR])
    fa = np.concatenate([[-cap], a.flusso_attualizzato_EUR])
    a["cumulato_EUR"] = np.cumsum(f)[1:]
    a["cumulato_attualizzato_EUR"] = np.cumsum(fa)[1:]
    k = dict(
        FV_kWp=kwp, BESS_kWh=kwh, BESS_kW=kwh * C_RATE, CAPEX_FV=c_fv, CAPEX_BESS=c_bess, CAPEX=cap,
        produzione_MWh=a.produzione_kWh.mean() / 1e3,
        autocons_diretto_MWh=a.autoconsumo_diretto_kWh.mean() / 1e3,
        autocons_bess_MWh=a.autoconsumo_bess_kWh.mean() / 1e3,
        autocons_totale_MWh=a.autoconsumo_totale_kWh.mean() / 1e3,
        autoconsumo_pct=a.autoconsumo_totale_kWh.sum() / max(a.produzione_kWh.sum(), 1e-9),
        autosufficienza_pct=a.autoconsumo_totale_kWh.sum() / a.consumo_kWh.sum(),
        prelievo_MWh=a.prelievo_kWh.mean() / 1e3, immissione_MWh=a.immissione_kWh.mean() / 1e3,
        tagliata_MWh=a.tagliata_kWh.mean() / 1e3, clipping_MWh=a.clipping_kWh.mean() / 1e3,
        risparmio_anno1=a.risparmio_bolletta_EUR.iloc[0], ricavi_anno1=a.ricavi_immissione_EUR.iloc[0],
        incentivo_anno1=a.incentivo_autoconsumo_EUR.iloc[0],
        risparmio_attualizzato=(a.risparmio_bolletta_EUR * sconto).sum(),
        ricavi_attualizzati=(a.ricavi_immissione_EUR * sconto).sum(),
        incentivi_attualizzati=(a.incentivo_autoconsumo_EUR * sconto).sum(),
        costi_attualizzati=((a.opex_EUR + a.sost_inverter_EUR + a.sost_bess_EUR) * sconto).sum(),
        VAN=fa.sum(), PbP=payback(f), PbP_attualizzato=payback(fa),
        sostituzioni_bess=int(a.sostituzioni_bess.sum()),
        cicli_eq_anno=float(a["cicli_equivalenti"].mean()) if "cicli_equivalenti" in a else 0.0,
        SoH_finale=float(a["SoH_fine_anno"].iloc[-1]) if "SoH_fine_anno" in a else np.nan,
    )
    prod, cons = max(a.produzione_kWh.sum(), 1e-9), a.consumo_kWh.sum()
    k.update(autoconsumo_diretto_pct=a.autoconsumo_diretto_kWh.sum() / prod,       # quote della produzione FV
             autoconsumo_bess_pct=a.autoconsumo_bess_kWh.sum() / prod,
             immissione_pct=a.immissione_kWh.sum() / prod,
             prelievo_pct=a.prelievo_kWh.sum() / cons,                             # quota dei consumi presa dalla rete
             beneficio_anno1=a.flusso_EUR.iloc[0],
             energia_condivisa_MWh=a.energia_condivisa_kWh.mean() / 1e3,
             premio_sociale_totale_EUR=a.premio_sociale_EUR.sum(),
             arbitraggio_MWh=a.scarica_arbitraggio_kWh.mean() / 1e3,
             carica_rete_arbitraggio_MWh=a.carica_rete_arbitraggio_kWh.mean() / 1e3,
             arbitraggio_anno1=a.arbitraggio_EUR.iloc[0],
             arbitraggio_attualizzato=(a.arbitraggio_EUR * sconto).sum())
    if len(a) == 1:
        # ANNO CLIENTE (un solo anno simulato): economia semplificata. Il beneficio netto del primo anno
        # (risparmio + ricavi - OPEX) si considera costante per VITA_UTILE anni, senza sostituzioni né variazioni
        # di prezzo: payback semplice = CAPEX / beneficio; VAN = -CAPEX + beneficio x fattore di annualità.
        # (il beneficio comprende anche l'incentivo sull'autoconsumo, se INCENTIVO_AUTOCONSUMO_EUR_KWH > 0)
        B, i, n = k["beneficio_anno1"], TASSO_ATTUALIZZAZIONE, VITA_UTILE
        fatt = (1 - (1 + i) ** -n) / i if i > 0 else n
        k.update(VAN=-cap + B * fatt,
                 PbP=cap / B if B > 0 else np.nan,
                 PbP_attualizzato=(-math.log(1 - i * cap / B) / math.log(1 + i)) if B > 0 and i * cap / B < 1 else np.nan,
                 risparmio_attualizzato=k["risparmio_anno1"] * fatt, ricavi_attualizzati=k["ricavi_anno1"] * fatt,
                 incentivi_attualizzati=k["incentivo_anno1"] * fatt, arbitraggio_attualizzato=k["arbitraggio_anno1"] * fatt)
    k["costo_punto_autosuff"] = cap / (k["autosufficienza_pct"] * 100)
    return k, a


# #####################################################################################
#  8. MATRICI E CONFIGURAZIONE OTTIMA
# #####################################################################################
# Ogni configurazione "compra" un grado di autosufficienza (quota dei consumi coperta da FV + BESS)
# a fronte di una spesa (CAPEX) e ha un proprio rendimento (VAN, payback). Procedura:
#   1. VINCOLI: si scartano le configurazioni con CAPEX > BUDGET_CLIENTE_EUR (rigido; se nessuna rientra si segnala
#      la più vicina e si prosegue senza budget), poi quelle con VAN < VAN_MINIMO_EUR o payback > PBP_MAX_ANNI
#      (se nessuna li rispetta si prosegue senza questi due vincoli, con un avviso)
#   2. sulle configurazioni ammissibili si calcolano tutti gli ottimi:
#      - su un solo obiettivo: autosufficienza max, VAN max, payback min, CAPEX min, energia immessa non condivisa min
#        (a parità si preferisce la configurazione migliore sull'indicatore indicato in 'come_e_scelta')
#      - combinati: ogni indicatore è normalizzato 0-1 tra la peggiore (0) e la migliore (1) delle ammissibili,
#        punteggio = somma(peso x valore normalizzato) / somma dei pesi; vince il punteggio più alto
#      - ginocchio (frontiera efficiente CAPEX/autosufficienza) e target (AUTOSUFFICIENZA_TARGET), facoltativi
#   3. la configurazione proposta è quella del criterio CRITERIO_OTTIMO; tutti gli ottimi sono riportati in Excel,
#      nel grafico 11 e in relazione.
def griglia(vmin, vmax, passo):
    return [vmin + i * passo for i in range(int(round((vmax - vmin) / passo)) + 1)]


def frontiera_efficiente(d):
    d = d.sort_values(["CAPEX", "autosufficienza_pct"], ascending=[True, False])
    tieni, migliore = [], -1.0
    for i, a in zip(d.index, d.autosufficienza_pct):
        if a > migliore + 1e-6:
            tieni.append(i)
            migliore = a
    return d.loc[tieni]


def inviluppo_concavo(f):
    """Parte 'convessa' della frontiera: lungo di essa il costo marginale cresce sempre."""
    h = []
    for x, y, i in zip(f.CAPEX, f.autosufficienza_pct, f.index):
        while len(h) >= 2 and (h[-1][0] - h[-2][0]) * (y - h[-2][1]) - (h[-1][1] - h[-2][1]) * (x - h[-2][0]) >= 0:
            h.pop()
        h.append((x, y, i))
    return f.loc[[p[2] for p in h]]


# indicatori utilizzabili nei pesi degli ottimi combinati: nome -> (colonna dei risultati, verso migliore)
METRICHE_OTTIMO = {"capex": ("CAPEX", "min"), "autosufficienza": ("autosufficienza_pct", "max"),
                   "pbp": ("PbP", "min"), "van": ("VAN", "max"),
                   "immessa_non_condivisa": ("immissione_MWh", "min"), "autoconsumo": ("autoconsumo_pct", "max")}


def ottimi_combinati():
    """{nome: pesi} degli ottimi combinati (predefiniti + OTTIMI_PERSONALIZZATI)."""
    d = {"assoluto": PESI_OTTIMO_ASSOLUTO, "finanziario": PESI_OTTIMO_FINANZIARIO,
         "energetico": PESI_OTTIMO_ENERGETICO, "prudente": PESI_OTTIMO_PRUDENTE}
    d.update(OTTIMI_PERSONALIZZATI or {})
    return d


def punteggio_pesato(d, pesi):
    """Punteggio 0-1 di ogni configurazione di d: media pesata degli indicatori normalizzati
    (1 = la migliore di d per quell'indicatore, 0 = la peggiore; payback non calcolabile = 0)."""
    tot, somma = pd.Series(0.0, index=d.index), 0.0
    for m, w in pesi.items():
        if m not in METRICHE_OTTIMO:
            sys.exit(f"   STOP: indicatore '{m}' non riconosciuto nei pesi degli ottimi. Ammessi: {', '.join(METRICHE_OTTIMO)}")
        if not w:
            continue
        col, verso = METRICHE_OTTIMO[m]
        x = d[col].astype(float)
        lo, hi = x.min(), x.max()
        if hi > lo:
            v = (x - lo) / (hi - lo)
            v = 1 - v if verso == "min" else v
        else:
            v = pd.Series(1.0, index=d.index)
        tot += float(w) * v.fillna(0.0)
        somma += abs(float(w))
    return tot / somma if somma > 0 else tot


def _migliore(d, chiavi, crescente):
    """Indice della prima configurazione di d ordinata per le colonne 'chiavi' (NaN in fondo)."""
    return d.sort_values(chiavi, ascending=crescente, na_position="last").index[0]


def scegli_ottimo(g):
    g = g.copy()
    note = []                                            # avvisi sui vincoli (riportati anche in relazione)
    # 1. vincolo di budget (rigido)
    g["entro_budget"] = True
    budget_superato = False
    if BUDGET_CLIENTE_EUR:
        g["entro_budget"] = g.CAPEX <= BUDGET_CLIENTE_EUR
        if not g.entro_budget.any():
            v = g.loc[g.CAPEX.idxmin()]
            msg = (f"Nessuna configurazione rientra nel budget di {_it(BUDGET_CLIENTE_EUR)} €: la più vicina è "
                   f"FV {v.FV_kWp:g} kWp + BESS {v.BESS_kWh:g} kWh con CAPEX {_it(v.CAPEX)} € "
                   f"({_it(v.CAPEX - BUDGET_CLIENTE_EUR)} € oltre il budget). Ottimi calcolati senza vincolo di budget.")
            print(f"   ! {msg}")
            note.append(msg)
            budget_superato = True
            g["entro_budget"] = True
        else:
            print(f"   Budget {_it(BUDGET_CLIENTE_EUR)} €: {int(g.entro_budget.sum())}/{len(g)} configurazioni entro il budget")
    # 2. vincoli economici
    g["ammissibile"] = g.entro_budget & (g.VAN >= VAN_MINIMO_EUR) & (g.PbP <= PBP_MAX_ANNI)
    base = g[g.ammissibile]
    vincoli_economici = True
    if base.empty:
        msg = (f"Nessuna configurazione rispetta VAN >= {_it(VAN_MINIMO_EUR)} € e payback <= {PBP_MAX_ANNI} anni"
               + (" entro il budget" if BUDGET_CLIENTE_EUR and not budget_superato else "")
               + ": ottimi cercati senza questi due vincoli.")
        print(f"   ! {msg}")
        note.append(msg)
        base = g[g.entro_budget]
        vincoli_economici = False
    fr = frontiera_efficiente(base)
    inv = inviluppo_concavo(fr)
    g["frontiera"] = g.index.isin(fr.index)

    # 3. ottimi
    scelte = {}
    combinati = ottimi_combinati()
    punteggi = {}
    for nome, pesi in combinati.items():
        p = punteggio_pesato(base, pesi)
        punteggi[nome] = p
        i = p.idxmax()
        testo_pesi = ", ".join(f"{m} {w:g}" for m, w in pesi.items() if w)
        scelte[nome] = (i, f"punteggio pesato massimo ({testo_pesi}): {p[i]:.2f}")
    scelte["autosufficienza"] = (_migliore(base, ["autosufficienza_pct", "CAPEX"], [False, True]),
                                 "autosufficienza massima (a parità: CAPEX minore)")
    scelte["van"] = (_migliore(base, ["VAN", "CAPEX"], [False, True]), "VAN massimo (a parità: CAPEX minore)")
    scelte["pbp"] = (_migliore(base, ["PbP", "VAN"], [True, False]), "payback minimo (a parità: VAN maggiore)")
    scelte["capex"] = (_migliore(base, ["CAPEX", "autosufficienza_pct"], [True, False]),
                       "investimento minimo (a parità: autosufficienza maggiore)")
    scelte["min_immessa"] = (_migliore(base, ["immissione_MWh", "autosufficienza_pct"], [True, False]),
                             "minima energia immessa non condivisa (a parità: autosufficienza maggiore)")
    if len(fr) >= 3:
        x = (fr.CAPEX - fr.CAPEX.min()) / max(fr.CAPEX.max() - fr.CAPEX.min(), 1e-9)
        y = (fr.autosufficienza_pct - fr.autosufficienza_pct.min()) / \
            max(fr.autosufficienza_pct.max() - fr.autosufficienza_pct.min(), 1e-9)
        scelte["ginocchio"] = ((y - x).idxmax(), "piega della frontiera spesa/autosufficienza")
    else:
        scelte["ginocchio"] = (fr.index[-1], "frontiera troppo corta: ultimo punto")
    ok = base[base.autosufficienza_pct >= AUTOSUFFICIENZA_TARGET]
    scelte["target"] = ((ok.sort_values(["CAPEX", "VAN"], ascending=[True, False]).index[0],
                         f"la più economica con autosufficienza >= {AUTOSUFFICIENZA_TARGET:.0%}") if len(ok) else
                        (base.autosufficienza_pct.idxmax(), f"target {AUTOSUFFICIENZA_TARGET:.0%} non raggiungibile: "
                                                            "massima autosufficienza"))
    ordine = (["assoluto", "finanziario", "energetico", "prudente"]
              + [c for c in combinati if c not in ("assoluto", "finanziario", "energetico", "prudente")]
              + ["autosufficienza", "van", "pbp", "capex", "min_immessa", "ginocchio", "target"])
    if CRITERIO_OTTIMO not in scelte:
        sys.exit(f"   STOP: CRITERIO_OTTIMO = '{CRITERIO_OTTIMO}' non riconosciuto. Valori ammessi: {', '.join(ordine)}")
    nomi = _nomi_criteri()
    colonne = ["FV_kWp", "BESS_kWh", "CAPEX", "autosufficienza_pct", "autoconsumo_pct", "VAN", "PbP", "immissione_MWh",
               "costo_punto_autosuff"]
    criteri = pd.DataFrame([dict(criterio=c, ottimo=nomi.get(c, c), scelto="<<" if c == CRITERIO_OTTIMO else "",
                                 **g.loc[scelte[c][0], colonne].to_dict(),
                                 punteggio=punteggi[c][scelte[c][0]] if c in punteggi else np.nan,
                                 come_e_scelta=scelte[c][1]) for c in ordine])
    criteri.attrs.update(note=note, budget_superato=budget_superato, vincoli_economici=vincoli_economici,
                         n_ammissibili=len(base) if vincoli_economici else 0)
    f = fr[["FV_kWp", "BESS_kWh", "CAPEX", "autosufficienza_pct", "VAN", "PbP"]].copy()
    f["ΔCAPEX_€"] = f.CAPEX.diff()
    f["Δautosufficienza_punti"] = f.autosufficienza_pct.diff() * 100
    f["costo_marginale_€_per_punto"] = f["ΔCAPEX_€"] / f["Δautosufficienza_punti"]
    f["su_inviluppo"] = f.index.isin(inv.index)
    io = scelte[CRITERIO_OTTIMO][0]
    f["ottimo"] = np.where(f.index == io, "<<", "")
    for nome, p in punteggi.items():                     # punteggi anche nel riepilogo della griglia
        g[f"punteggio_{nome}"] = p.reindex(g.index)
    return (g.at[io, "FV_kWp"], g.at[io, "BESS_kWh"]), criteri, f.reset_index(drop=True), g


def tabelle_marginali(g):
    """Cosa cambia aggiungendo un passo di FV (a BESS fissa) o un passo di BESS (a FV fisso)."""
    mf, mb = [], []
    for e, d in g.groupby("BESS_kWh"):
        d = d.sort_values("FV_kWp")
        for (_, b), (_, a) in zip(d.iloc[:-1].iterrows(), d.iloc[1:].iterrows()):
            mf.append({"BESS_kWh": e, "da_FV_kWp": b.FV_kWp, "a_FV_kWp": a.FV_kWp, "ΔCAPEX_€": a.CAPEX - b.CAPEX,
                       "Δimmissione_MWh_anno": a.immissione_MWh - b.immissione_MWh,
                       "Δautoconsumo_MWh_anno": a.autocons_totale_MWh - b.autocons_totale_MWh,
                       "Δricavi_att_€": a.ricavi_attualizzati - b.ricavi_attualizzati,
                       "Δrisparmi_att_€": a.risparmio_attualizzato - b.risparmio_attualizzato,
                       "Δincentivi_att_€": a.incentivi_attualizzati - b.incentivi_attualizzati,
                       "ΔVAN_€": a.VAN - b.VAN, "ΔVAN_per_kWp_€": (a.VAN - b.VAN) / (a.FV_kWp - b.FV_kWp)})
    for p, d in g.groupby("FV_kWp"):
        d = d.sort_values("BESS_kWh")
        for (_, b), (_, a) in zip(d.iloc[:-1].iterrows(), d.iloc[1:].iterrows()):
            mb.append({"FV_kWp": p, "da_BESS_kWh": b.BESS_kWh, "a_BESS_kWh": a.BESS_kWh, "ΔCAPEX_€": a.CAPEX - b.CAPEX,
                       "Δautoconsumo_bess_MWh_anno": a.autocons_bess_MWh - b.autocons_bess_MWh,
                       "Δimmissione_MWh_anno": a.immissione_MWh - b.immissione_MWh,
                       "Δrisparmi_att_€": a.risparmio_attualizzato - b.risparmio_attualizzato,
                       "Δricavi_att_€": a.ricavi_attualizzati - b.ricavi_attualizzati,
                       "Δincentivi_att_€": a.incentivi_attualizzati - b.incentivi_attualizzati,
                       "ΔVAN_€": a.VAN - b.VAN, "ΔVAN_per_kWh_€": (a.VAN - b.VAN) / (a.BESS_kWh - b.BESS_kWh)})
    return pd.DataFrame(mf), pd.DataFrame(mb)


def tabella_confronti(risultati):
    voci = ["FV_kWp", "BESS_kWh", "CAPEX", "produzione_MWh", "autocons_totale_MWh", "autoconsumo_pct",
            "autosufficienza_pct", "immissione_MWh", "risparmio_anno1", "ricavi_anno1", "incentivo_anno1", "risparmio_attualizzato",
            "ricavi_attualizzati", "incentivi_attualizzati", "VAN", "PbP"]
    righe = []
    for A, B in CONFRONTI:
        if A not in risultati or B not in risultati:
            continue
        for v in voci:
            righe.append({"confronto": f"{A[0]:g}+{A[1]:g} vs {B[0]:g}+{B[1]:g}", "indicatore": v,
                          "A": risultati[A][v], "B": risultati[B][v], "differenza_A-B": risultati[A][v] - risultati[B][v]})
    return pd.DataFrame(righe)


# Matrici esportate: solo valori percentuali per l'energia, più gli indicatori economici.
# (nome foglio, colonna dei risultati, descrizione, formato, verde per valori alti/bassi, solo una volta?)
INDICATORI_MATRICI = [
    ("Autoconsumo diretto %", "autoconsumo_diretto_pct", "Energia FV consumata istantaneamente / produzione FV", "0.0%", "alto"),
    ("Autoconsumo da BESS %", "autoconsumo_bess_pct", "Energia scaricata dal BESS verso i carichi / produzione FV", "0.0%", "alto"),
    ("Autoconsumo totale %", "autoconsumo_pct", "(autoconsumo diretto + da BESS) / produzione FV", "0.0%", "alto"),
    ("Immissione %", "immissione_pct", "Energia immessa in rete / produzione FV", "0.0%", "basso"),
    ("Autosufficienza %", "autosufficienza_pct", "(autoconsumo diretto + da BESS) / consumi", "0.0%", "alto"),
    ("CAPEX", "CAPEX", "Investimento iniziale FV + BESS [€]", "#,##0", "basso"),
    ("CAPEX per punto autosuff.", "costo_punto_autosuff", "CAPEX / autosufficienza [€ per punto %]", "#,##0", "basso"),
    ("VAN", "VAN", "Valore attuale netto [€]", "#,##0", "alto"),
    ("PbP", "PbP", "Payback semplice [anni]", "0.0", "basso"),
    ("PbP attualizzato", "PbP_attualizzato", "Payback attualizzato [anni]", "0.0", "basso"),
    ("Immessa non condivisa", "immissione_MWh", "Energia immessa e non condivisa, venduta senza premio (in 'sito': energia "
     "immessa in rete) [MWh/anno]", "#,##0.0", "basso"),
]


def matrici_risultati(g):
    """Risultati di un'analisi -> {nome indicatore: matrice FV (righe) x BESS (colonne)}."""
    return {nome: g.pivot(index="FV_kWp", columns="BESS_kWh", values=col) for nome, col, *_ in INDICATORI_MATRICI}


def analisi_consumi_notturni(sc, kwp):
    """Anno 1: consumi quando il FV non produce (per notte, da mezzogiorno a mezzogiorno) e energia
    che un BESS senza limiti potrebbe spostare: min(surplus diurno x rendimento, deficit fino al giorno dopo)."""
    Q = sc.q_anno
    car, pv1 = sc.consumi[:Q], sc.pv_kwp[:Q]
    notte = pv1 / DT <= 0.002
    n_id = (np.arange(Q) + 48) // Q_GIORNO
    pn = pd.DataFrame({"g": n_id, "e": np.where(notte, car, 0.0), "p": np.where(notte, car / DT, np.nan)}) \
        .groupby("g").agg(E_notte=("e", "sum"), P_max=("p", "max")).iloc[1:-1]
    pn["data"] = sc.giorni[pn.index]
    pv = pv1 * kwp
    S = pd.Series(np.clip(pv - car, 0, None)).groupby(np.arange(Q) // Q_GIORNO).sum()
    D = pd.Series(np.clip(car - pv, 0, None)).groupby((np.arange(Q) - 48) // Q_GIORNO).sum().reindex(S.index).fillna(0)
    pg = pd.DataFrame({"surplus": S, "deficit": D, "spostabile": np.minimum(S * RENDIMENTO_ROUND_TRIP, D)})
    pg["data"] = sc.giorni[:sc.giorni_anno][pg.index]
    fin = (SOC_MAX - SOC_MIN) * math.sqrt(RENDIMENTO_ROUND_TRIP)
    righe = [dict(base=n, statistica=lab, energia_kWh=v, capacita_nominale_kWh=v / fin,
                  capacita_nominale_fine_vita_kWh=v / fin / SOH_FINE_VITA)
             for n, s in [("consumo notturno", pn.E_notte), ("energia spostabile", pg.spostabile)]
             for lab, v in [("media", s.mean()), ("P50", s.quantile(.5)), ("P75", s.quantile(.75)), ("P90", s.quantile(.9))]]
    return pn, pg, pd.DataFrame(righe)


# #####################################################################################
#  9. GRAFICI
# #####################################################################################
def grafici(sc, r, kpi, fl, pn, pg, matrici, g, ottimo, criteri, out):
    """Grafici di un'analisi nella cartella out. Con un solo anno simulato (anno cliente) i grafici pluriennali
    (06 SoC e degrado, 07 flussi annui, 08 flussi di cassa) non vengono prodotti."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import matplotlib.dates as mdates
    from matplotlib.ticker import MaxNLocator
    plt.rcParams.update({"figure.dpi": 110, "axes.grid": True, "grid.alpha": .3, "font.size": 9})
    os.makedirs(out, exist_ok=True)
    pluriennale = sc.n_anni > 1
    periodo = "anno 1 (bootstrap)" if pluriennale else \
        f"anno cliente {sc.giorni[0]:%m/%Y}-{sc.giorni[-1]:%m/%Y}"
    tag = f"FV {r['kwp']:g} kWp + BESS {r['kwh']:g} kWh ({ACCOPPIAMENTO_BESS})"
    nome_van = "VAN" if pluriennale else "VAN semplificato"
    mesi = ["Gen", "Feb", "Mar", "Apr", "Mag", "Giu", "Lug", "Ago", "Set", "Ott", "Nov", "Dic"]
    S, G = sc.q_anno, sc.giorni_anno
    mese_q = np.repeat(np.asarray(sc.giorni[:G].month), Q_GIORNO)
    ore = np.arange(Q_GIORNO) / 4

    def salva(fig, nome):
        fig.tight_layout()
        fig.savefig(os.path.join(out, nome), dpi=130)
        if not MOSTRA_GRAFICI:
            plt.close(fig)

    # 01 giornata media di ogni mese: consumi coperti da FV diretto, scarica BESS e prelievo dalla rete
    fig, ax = plt.subplots(3, 4, figsize=(16, 10), sharex=True, sharey=True)
    for i, a in enumerate(ax.flat):
        sel = mese_q == i + 1
        a.set_title(mesi[i], fontsize=10)
        if not sel.any():                                   # mese non presente nei dati
            a.axis("off")
            continue
        med = lambda x: (x[:S][sel] / DT).reshape(-1, Q_GIORNO).mean(0)        # kW medi di ogni quarto d'ora
        diretto, prel, imm = med(r["diretto"]), med(r["prelievo"]), med(r["immissione"])
        bess = med(r["scarica"]) if r["soc"] is not None else np.zeros(Q_GIORNO)
        # le tre aree impilate sommano al consumo: da dove arriva l'energia consumata
        a.stackplot(ore, diretto, bess, prel, colors=["#f7dc6f", "#2e8b57", "#9aa5b1"],
                    labels=["Consumo coperto da FV diretto", "Consumo coperto da scarica BESS", "Consumo coperto da rete (prelievo)"])
        a.fill_between(ore, 0, -imm, color="#7fb3ff", alpha=.7, label="Energia immessa in rete")
        a.plot(ore, med(sc.consumi), color="C0", lw=1.2, label="Consumo")
        a.plot(ore, med(r["pv"]), color="#d35400", lw=1.8, label="Produzione FV")
        a.axhline(0, c="k", lw=.6)
        a.set_xticks([0, 6, 12, 18, 24])
        a.set_xlim(0, 24)
    for a in ax[:, 0]:
        a.set_ylabel("kW (media del mese)")
    for a in ax[-1, :]:
        a.set_xlabel("ora del giorno")
    h, l = ax[0, 0].get_legend_handles_labels()
    if not h:                                               # primo mese assente: legenda dal primo riquadro disponibile
        h, l = next(x.get_legend_handles_labels() for x in ax.flat if x.get_legend_handles_labels()[0])
    fig.legend(h, l, loc="lower center", ncol=6, fontsize=9, frameon=False)
    fig.suptitle(f"Giornata media di ogni mese - {periodo} - {tag}")
    fig.tight_layout(rect=(0, 0.04, 1, 0.97))
    fig.savefig(os.path.join(out, "01_giornata_media_mensile.png"), dpi=130)
    if not MOSTRA_GRAFICI:
        plt.close(fig)

    # 02 mappa annuale consumi e produzione
    fig, ax = plt.subplots(1, 2, figsize=(15, 5))
    for a, x, tit in [(ax[0], sc.consumi[:S], "Consumo [kW]"), (ax[1], r["pv"][:S], "Produzione FV [kW]")]:
        im = a.imshow((x / DT).reshape(G, Q_GIORNO).T, aspect="auto", origin="lower",
                      extent=[0, G, 0, 24], cmap="viridis")
        a.set_title(f"{tit} - {periodo}")
        a.set_xlabel(f"giorno (dal {sc.giorni[0]:%d/%m/%Y})")
        a.set_ylabel("ora")
        fig.colorbar(im, ax=a)
    salva(fig, "02_mappa_consumi_produzione.png")

    # 03 consumi a FV fermo e dimensionamento BESS
    fig, ax = plt.subplots(2, 2, figsize=(14, 9))
    pn = pn.copy()
    pn["mese"] = pd.DatetimeIndex(pn.data).month
    ax[0, 0].boxplot([pn[pn.mese == m].E_notte for m in range(1, 13)], showfliers=False)
    ax[0, 0].set_xticks(range(1, 13), mesi)
    ax[0, 0].plot(range(1, 13), [pn[pn.mese == m].E_notte.mean() for m in range(1, 13)], "o-", c="C3", label="media")
    ax[0, 0].set_title("Energia consumata con FV fermo, per notte [kWh]")
    ax[0, 0].legend()
    v = pn.E_notte
    ax[0, 1].hist(v, bins=40, color="C0", alpha=.7)
    for q, c in [(v.mean(), "C3"), (v.quantile(.5), "k"), (v.quantile(.75), "C2"), (v.quantile(.9), "C4")]:
        ax[0, 1].axvline(q, color=c, ls="--")
    ax[0, 1].legend([f"media {v.mean():.0f}", f"P50 {v.quantile(.5):.0f}", f"P75 {v.quantile(.75):.0f}", f"P90 {v.quantile(.9):.0f}"])
    ax[0, 1].set_title("Distribuzione del consumo notturno [kWh/notte]")
    dd = pd.DatetimeIndex(pg.data)
    ax[1, 0].plot(dd, pg.surplus, lw=.8, label="surplus FV")
    ax[1, 0].plot(dd, pg.deficit, lw=.8, label="deficit (12 -> 12)")
    ax[1, 0].plot(dd, pg.spostabile, lw=1.2, c="k", label="spostabile con BESS illimitato")
    ax[1, 0].set_title(f"Bilancio giornaliero con FV {r['kwp']:g} kWp [kWh]")
    ax[1, 0].legend(fontsize=7)
    ax[1, 0].xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax[1, 1].hist(pn.P_max, bins=40, color="C1", alpha=.7)
    ax[1, 1].axvline(pn.P_max.quantile(.95), color="k", ls="--", label=f"P95 {pn.P_max.quantile(.95):.0f} kW")
    ax[1, 1].set_title("Potenza massima notturna [kW] -> potenza del BESS")
    ax[1, 1].legend()
    salva(fig, "03_consumi_senza_FV_dimensionamento_BESS.png")

    # 05 settimane tipo
    fig, ax = plt.subplots(2, 1, figsize=(15, 9))
    for a, (mm, gg, tit) in zip(ax, [(1, 13, "Settimana invernale"), (6, 16, "Settimana estiva")]):
        cand = np.where((sc.giorni[:G].month == mm) & (sc.giorni[:G].day >= gg))[0]
        g0 = int(min(cand[0] if len(cand) else 0, G - 7))
        sl = slice(g0 * Q_GIORNO, (g0 + 7) * Q_GIORNO)
        t = pd.date_range(sc.giorni[g0], periods=7 * Q_GIORNO, freq="15min")
        a.plot(t, sc.consumi[sl] / DT, "C0", lw=1, label="Consumo")
        a.plot(t, r["pv"][sl] / DT, "C1", lw=1, label="FV")
        a.fill_between(t, 0, r["prelievo"][sl] / DT, color="grey", alpha=.35, label="Prelievo")
        a.fill_between(t, 0, -r["immissione"][sl] / DT, color="C9", alpha=.4, label="Immissione")
        if r["soc"] is not None:
            a.fill_between(t, 0, r["scarica"][sl] / DT, color="C2", alpha=.5, label="Scarica BESS")
            a2 = a.twinx()
            a2.plot(t, r["soc"][sl] * 100, "C3", lw=1.3)
            a2.set_ylim(0, 105)
            a2.set_ylabel("SoC %", color="C3")
            a2.grid(False)
        a.set_title(f"{tit} - {periodo} - {tag}")
        a.set_ylabel("kW")
        a.legend(loc="upper left", ncol=6, fontsize=7)
        a.xaxis.set_major_formatter(mdates.DateFormatter("%a %d/%m"))
    salva(fig, "05_settimane_tipo.png")

    # 06 SoC e degrado (solo analisi pluriennale)
    if r["soc"] is not None and pluriennale:
        fig, ax = plt.subplots(3, 1, figsize=(14, 11))
        soc_g = r["soc"].reshape(-1, Q_GIORNO) * 100
        t = np.arange(len(soc_g)) / G + sc.anni[0]
        ax[0].fill_between(t, soc_g.min(1), soc_g.max(1), alpha=.3, label="min-max giornaliero")
        ax[0].plot(t, pd.Series(soc_g.mean(1)).rolling(30, min_periods=1).mean(), "C3", label="media mobile 30 gg")
        for lim in (SOC_MIN, SOC_MAX):
            ax[0].axhline(lim * 100, c="k", ls=":")
        ax[0].set_ylabel("SoC % (della capacità attuale)")
        ax[0].legend()
        ax[0].set_title(f"Stato di carica e degrado BESS {r['kwh']:g} kWh")
        ax[1].plot(t, r["soh_g"] * 100, "C2", label="SoH")
        ax[1].axhline(SOH_FINE_VITA * 100, c="r", ls="--", label="fine vita")
        a2 = ax[1].twinx()
        a2.plot(t, r["soh_g"] * r["kwh"] * (SOC_MAX - SOC_MIN), "C4", lw=.8)
        a2.set_ylabel("kWh utili", color="C4")
        a2.grid(False)
        ax[1].set_ylabel("SoH %")
        ax[1].legend(loc="lower left")
        ax[2].bar(fl.anno, fl.cicli_equivalenti, color="C0")
        ax[2].set_ylabel("cicli equivalenti / anno")
        for _, rr in fl[fl.sostituzioni_bess > 0].iterrows():
            ax[2].annotate("sostituzione", (rr.anno, rr.cicli_equivalenti), ha="center", va="bottom", color="r")
        for a in ax:
            a.xaxis.set_major_locator(MaxNLocator(integer=True))
        salva(fig, "06_SoC_degrado_BESS.png")

    # 07 flussi energetici annui e 08 flussi di cassa (solo analisi pluriennale)
    if not pluriennale:
        fl = None
    if fl is not None:
        grafici_pluriennali(fl, kpi, tag, salva, plt)

    # 09 matrici
    _grafici_matrici(matrici, g, ottimo, criteri, salva, plt, nome_van, periodo)


def grafici_pluriennali(fl, kpi, tag, salva, plt):
    """07 flussi energetici annui e 08 flussi di cassa sui 20 anni."""
    fig, ax = plt.subplots(figsize=(14, 6))
    ax.bar(fl.anno, fl.autoconsumo_diretto_kWh / 1e3, color="#f2a900", label="Autoconsumo diretto")
    ax.bar(fl.anno, fl.autoconsumo_bess_kWh / 1e3, bottom=fl.autoconsumo_diretto_kWh / 1e3, color="#2e8b57", label="Da BESS")
    ax.bar(fl.anno, fl.prelievo_kWh / 1e3, bottom=fl.autoconsumo_totale_kWh / 1e3, color="#9aa5b1", label="Prelievo")
    ax.bar(fl.anno, -fl.immissione_kWh / 1e3, color="#4169e1", label="Immissione")
    ax.plot(fl.anno, fl.produzione_kWh / 1e3, "k^--", label="Produzione FV")
    ax.set_ylabel("MWh/anno")
    ax.set_title(f"Flussi energetici annui - {tag}")
    ax.legend(ncol=5, fontsize=8)
    salva(fig, "07_flussi_annui.png")

    # 08 flussi di cassa
    fig, ax = plt.subplots(figsize=(14, 6))
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    if not dist:
        ax.bar(fl.anno, fl.risparmio_bolletta_EUR / 1e3, color="#2e8b57", label="Minore acquisto di energia")
    ax.bar(fl.anno, fl.ricavi_immissione_EUR / 1e3, bottom=fl.risparmio_bolletta_EUR / 1e3, color="#4169e1",
           label="Vendita energia immessa" if dist else "Ricavi immissione")
    ax.bar(fl.anno, fl.incentivo_autoconsumo_EUR / 1e3, bottom=(fl.risparmio_bolletta_EUR + fl.ricavi_immissione_EUR) / 1e3,
           color="#f2a900", label="Premio energia condivisa (produttore)" if dist else "Incentivo autoconsumo")
    ax.bar(fl.anno, (fl.opex_EUR + fl.sost_inverter_EUR + fl.sost_bess_EUR) / 1e3, color="#c0392b", label="OPEX + sostituzioni")
    xx = np.concatenate([[fl.anno.iloc[0] - 1], fl.anno])
    ax.plot(xx, np.concatenate([[-kpi["CAPEX"]], fl.cumulato_EUR]) / 1e3, "k-o", ms=3, label="Cumulato")
    ax.plot(xx, np.concatenate([[-kpi["CAPEX"]], fl.cumulato_attualizzato_EUR]) / 1e3, "k--", label="Cumulato attualizzato")
    ax.axhline(0, c="k", lw=.8)
    ax.set_ylabel("k€")
    pbp = f"{kpi['PbP']:.1f}" if not np.isnan(kpi["PbP"]) else f">{VITA_UTILE}"
    ax.set_title(f"Flussi di cassa - {tag} | CAPEX {kpi['CAPEX'] / 1e3:.0f} k€, VAN {kpi['VAN'] / 1e3:.0f} k€, PbP {pbp} anni")
    ax.legend(fontsize=8)
    salva(fig, "08_flussi_cassa.png")


# simboli dei punti ottimi nei grafici: (marcatore, colore, dimensione); il primo è sempre la configurazione proposta
STILI_OTTIMI = [("*", "#c0392b", 300), ("^", "#2471a3", 120), ("s", "#8e44ad", 100), ("D", "#e67e22", 90),
                ("P", "#16a085", 120), ("X", "#7f8c8d", 110), ("v", "#d4ac0d", 110), ("h", "#1abc9c", 110),
                ("<", "#a04000", 100), (">", "#5b2c6f", 100), ("o", "#273746", 90)]


def gruppi_ottimi(criteri):
    """Criteri raggruppati per configurazione (più ottimi coincidono spesso): lista di
    (riga del primo criterio, [criteri], contiene il proposto), con la configurazione proposta per prima."""
    gr = {}
    for _, c in criteri.iterrows():
        k = (c.FV_kWp, c.BESS_kWh)
        if k not in gr:
            gr[k] = [c, [], False]
        gr[k][1].append(c.criterio)
        gr[k][2] = gr[k][2] or bool(c.scelto)
    return sorted([tuple(v) for v in gr.values()], key=lambda v: not v[2])


def _grafici_matrici(matrici, g, ottimo, criteri, salva, plt, nome_van, periodo):
    """09 matrici, 10 analisi marginale, 11 ottimo tecnico-economico."""
    from matplotlib.patches import Rectangle
    voci = [("VAN", f"{nome_van} [k€]", 1e-3, "RdYlGn"), ("PbP", "Payback semplice [anni]", 1, "RdYlGn_r"),
            ("Autosufficienza %", "Autosufficienza [% consumi]", 100, "Greens"),
            ("CAPEX per punto autosuff.", "CAPEX per punto di autosufficienza [k€/punto]", 1e-3, "RdYlGn_r"),
            ("Autoconsumo totale %", "Autoconsumo totale [% produzione]", 100, "Blues"),
            ("Autoconsumo da BESS %", "Autoconsumo da BESS [% produzione]", 100, "Oranges")]
    nr, nc = matrici["VAN"].shape
    fs = 7 if nr * nc <= 60 else (5 if nr * nc <= 300 else 0)
    px = 1 if nc <= 12 else 2
    fig, ax = plt.subplots(2, 3, figsize=(max(17, nc * 1.1), max(9, nr * 0.9)))
    for a, (k, tit, f, cm) in zip(ax.flat, voci):
        M = matrici[k].astype(float) * f
        im = a.imshow(M.values, cmap=cm, aspect="auto")
        a.set_xticks(range(0, nc, px), [f"{c:g}" for c in M.columns[::px]], fontsize=7)
        a.set_yticks(range(nr), [f"{i:g}" for i in M.index], fontsize=7)
        a.set_xlabel("BESS [kWh]")
        a.set_ylabel("FV [kWp]")
        a.set_title(tit)
        a.grid(False)
        if fs:
            for i in range(nr):
                for j in range(nc):
                    vv = M.values[i, j]
                    dec = 1 if k in ("PbP", "CAPEX per punto autosuff.") else 0
                    a.text(j, i, "-" if np.isnan(vv) else f"{vv:.{dec}f}", ha="center", va="center", fontsize=fs)
        if ottimo[0] in list(M.index) and ottimo[1] in list(M.columns):
            i, j = list(M.index).index(ottimo[0]), list(M.columns).index(ottimo[1])
            a.add_patch(Rectangle((j - .5, i - .5), 1, 1, fill=False, ec="black", lw=2.2))
        fig.colorbar(im, ax=a)
    fig.suptitle(f"{periodo} - riquadro nero = configurazione ottima ({CRITERIO_OTTIMO}): "
                 f"FV {ottimo[0]:g} kWp + BESS {ottimo[1]:g} kWh")
    salva(fig, "09_matrici.png")

    # 10 analisi marginale (al massimo 7 curve)
    tutte = sorted(g.BESS_kWh.unique())
    sel = tutte if len(tutte) <= 7 else sorted({tutte[int(round(x))] for x in np.linspace(0, len(tutte) - 1, 7)})
    fig, ax = plt.subplots(1, 3, figsize=(17, 5.5))
    for e in sel:
        d = g[g.BESS_kWh == e].sort_values("FV_kWp")
        ax[0].plot(d.FV_kWp, d.VAN / 1e3, "o-", ms=3, label=f"BESS {e:g}")
        ax[1].plot(d.FV_kWp, d.ricavi_attualizzati / 1e3, "o-", ms=3, label=f"BESS {e:g}")
        ax[2].plot(d.FV_kWp, d.VAN.diff() / d.FV_kWp.diff(), "o-", ms=3, label=f"BESS {e:g}")
    ax[0].set_title(f"{nome_van} [k€] vs taglia FV")
    ax[1].set_title("Ricavi da immissione attualizzati [k€]")
    ax[2].set_title(f"{nome_van} marginale [€ per kWp aggiunto]")
    ax[2].axhline(0, c="k", lw=.8)
    for a in ax:
        a.set_xlabel("FV [kWp]")
        a.legend(fontsize=7)
    salva(fig, "10_analisi_marginale.png")

    # 11 ottimo tecnico-economico
    fig, ax = plt.subplots(1, 2, figsize=(17, 7))
    am, na, fr = g[g.ammissibile], g[~g.ammissibile], g[g.frontiera].sort_values("CAPEX")
    gruppi = gruppi_ottimi(criteri)
    for a, col, ylab, yk in [(ax[0], "autosufficienza_pct", "Autosufficienza [% consumi]", 100),
                             (ax[1], "VAN", f"{nome_van} [k€]", 1e-3)]:
        a.scatter(na.CAPEX / 1e3, na[col] * yk, s=12, c="lightgrey", label="non ammissibili (budget/VAN/payback)")
        pts = a.scatter(am.CAPEX / 1e3, am[col] * yk, s=18, c=am.BESS_kWh, cmap="viridis", label="ammissibili")
        if col == "autosufficienza_pct":
            a.plot(fr.CAPEX / 1e3, fr[col] * yk, "k-", lw=1.2, label="frontiera efficiente")
        else:
            a.scatter(fr.CAPEX / 1e3, fr[col] * yk, s=40, facecolors="none", edgecolors="k", lw=.8, label="sulla frontiera")
        for j, (c, elenco, scelto) in enumerate(gruppi):
            mk, co, sz = STILI_OTTIMI[j % len(STILI_OTTIMI)]
            a.scatter(c.CAPEX / 1e3, c[col] * yk, marker=mk, c=co, s=sz, edgecolors="k", zorder=5,
                      label=f"{', '.join(elenco)}{' (scelto)' if scelto else ''}: {c.FV_kWp:g} kWp + {c.BESS_kWh:g} kWh")
        a.set_xlabel("CAPEX [k€]")
        a.set_ylabel(ylab)
        fig.colorbar(pts, ax=a, label="BESS [kWh]")
    ax[0].axhline(AUTOSUFFICIENZA_TARGET * 100, c="magenta", ls=":", lw=1)
    ax[0].set_title(f"Quanto spendo e quanta autosufficienza ottengo - {periodo}")
    ax[1].set_title("Quanto spendo e quanto rende")
    ax[0].legend(fontsize=7, loc="lower right")
    salva(fig, "11_ottimo_tecnoeconomico.png")


# #####################################################################################
#  10. EXCEL
# #####################################################################################
def esporta_excel(path, A20, ACL, marg_fv, marg_bess, confronti, fl20, kpi20, dim_bess, bil_mensile):
    """A20 / ACL = risultati dell'analisi a 20 anni e dell'anno cliente:
    dict con g (riepilogo griglia), matrici, ottimo, criteri, frontiera, riepilogo, titolo."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.utils import get_column_letter
    F, FB = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True)
    FT, FN = Font(name="Arial", size=12, bold=True), Font(name="Arial", size=9, italic=True, color="555555")
    FS = Font(name="Arial", size=11, bold=True)
    HF, OTT = PatternFill("solid", fgColor="DDE4EE"), PatternFill("solid", fgColor="FFD966")
    sottile, spesso = Side(style="thin", color="999999"), Side(style="medium", color="000000")
    eur, pct = "#,##0", "0.0%"
    wb = Workbook()
    wb.remove(wb.active)

    def nuovo_foglio(nome, titolo, nota=""):
        ws = wb.create_sheet(nome[:31])
        ws["A1"], ws["A1"].font = titolo, FT
        if nota:
            ws["A2"], ws["A2"].font = nota, FN
        return ws

    def scrivi_tabella(ws, riga, df, formati=None, sottotitolo=None):
        """Scrive df a partire da 'riga'; ritorna la prima riga libera dopo la tabella."""
        if sottotitolo:
            ws.cell(riga, 1, sottotitolo).font = FS
            riga += 1
        for j, c in enumerate(df.columns, 1):
            x = ws.cell(riga, j, str(c))
            x.font, x.fill = FB, HF
            x.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
            w = ws.column_dimensions[get_column_letter(j)].width or 0
            ws.column_dimensions[get_column_letter(j)].width = max(w, 11, min(26, len(str(c)) + 2))
        ws.row_dimensions[riga].height = 42
        for i, row in enumerate(df.itertuples(index=False), riga + 1):
            for j, v in enumerate(row, 1):
                if isinstance(v, (float, np.floating)) and np.isnan(v):
                    v = None
                elif isinstance(v, np.generic):
                    v = v.item()
                x = ws.cell(i, j, v)
                x.font = F
                c = df.columns[j - 1]
                if formati and c in formati:
                    x.number_format = formati[c]
                elif isinstance(v, float):
                    x.number_format = "#,##0.00"
        return riga + len(df) + 3

    def tabella(nome, df, titolo, nota="", formati=None):
        ws = nuovo_foglio(nome, titolo, nota)
        scrivi_tabella(ws, 4, df, formati)
        ws.freeze_panes = "A5"
        return ws

    def blocco_matrice(ws, riga, sottotitolo, M, fmt, verso, ottimo):
        ws.cell(riga, 1, sottotitolo).font = FS
        riga += 1
        x = ws.cell(riga, 1, "FV [kWp] / BESS [kWh] ->")
        x.font, x.fill = FB, HF
        for j, c in enumerate(M.columns, 2):
            x = ws.cell(riga, j, float(c))
            x.font, x.fill, x.alignment = FB, HF, Alignment(horizontal="center")
        r0 = riga + 1
        for i, (idx, valori) in enumerate(M.iterrows(), r0):
            x = ws.cell(i, 1, float(idx))
            x.font, x.fill = FB, HF
            for j, v in enumerate(valori.values, 2):
                if isinstance(v, (float, np.floating)) and np.isnan(v):
                    x = ws.cell(i, j, f">{VITA_UTILE}" if fmt == "0.0" else "n.d.")
                else:
                    x = ws.cell(i, j, float(v))
                    x.number_format = fmt
                x.font = F
                x.border = Border(top=sottile, bottom=sottile, left=sottile, right=sottile)
        lo, hi = ("F8696B", "63BE7B") if verso == "alto" else ("63BE7B", "F8696B")
        ws.conditional_formatting.add(f"B{r0}:{get_column_letter(1 + M.shape[1])}{r0 + M.shape[0] - 1}",
                                      ColorScaleRule(start_type="min", start_color=lo, mid_type="percentile", mid_value=50,
                                                     mid_color="FFEB84", end_type="max", end_color=hi))
        if ottimo[0] in list(M.index) and ottimo[1] in list(M.columns):
            i, j = list(M.index).index(ottimo[0]) + r0, list(M.columns).index(ottimo[1]) + 2
            ws.cell(i, j).font = FB
            ws.cell(i, j).border = Border(top=spesso, bottom=spesso, left=spesso, right=spesso)
            ws.cell(i, 1).fill = ws.cell(riga, j).fill = OTT
            ws.cell(r0 + M.shape[0], 1, f"Bordo spesso = configurazione ottima (criterio '{CRITERIO_OTTIMO}'): "
                                        f"{ottimo[0]:g} kWp + {ottimo[1]:g} kWh").font = FN
        return r0 + M.shape[0] + 3

    # ---- ottimo e frontiera (due blocchi)
    fmt_crit = dict(CAPEX=eur, VAN=eur, PbP="0.0", autosufficienza_pct=pct, autoconsumo_pct=pct, costo_punto_autosuff=eur,
                    immissione_MWh="#,##0.0", punteggio="0.00")
    ws = nuovo_foglio("Ottimo_tecnoeconomico", "Configurazioni ottime: un obiettivo alla volta e combinazioni pesate",
                      f"Vincoli: CAPEX <= budget ({'nessuno' if not BUDGET_CLIENTE_EUR else f'{BUDGET_CLIENTE_EUR:,.0f} €'}), "
                      f"VAN >= {VAN_MINIMO_EUR:,.0f} € e payback <= {PBP_MAX_ANNI} anni. Ottimi combinati: indicatori "
                      "normalizzati 0-1 sulle configurazioni ammissibili e media pesata (pesi PESI_OTTIMO_...). "
                      "immissione_MWh = energia immessa non condivisa (in 'sito': immessa in rete) [MWh/anno]. Riga << = "
                      "CRITERIO_OTTIMO. Nell'anno cliente VAN e payback sono semplificati (beneficio del primo anno costante).")
    avvisi = [f"{X['titolo']}: {n}" for X in (A20, ACL) for n in X["criteri"].attrs.get("note", [])]
    for i, n in enumerate(avvisi, 3):
        ws.cell(i, 1, "! " + n).font = Font(name="Arial", size=9, bold=True, color="C00000")
    r = scrivi_tabella(ws, 4 + len(avvisi), A20["criteri"], fmt_crit, A20["titolo"])
    scrivi_tabella(ws, r, ACL["criteri"], fmt_crit, ACL["titolo"])
    fmt_fr = {"CAPEX": eur, "VAN": eur, "PbP": "0.0", "autosufficienza_pct": pct, "ΔCAPEX_€": eur,
              "Δautosufficienza_punti": "0.00", "costo_marginale_€_per_punto": eur}
    ws = nuovo_foglio("Frontiera_efficiente", "Frontiera efficiente spesa / autosufficienza",
                      "Costo marginale = CAPEX in più per ogni punto % di autosufficienza in più rispetto alla riga precedente. "
                      "su_inviluppo = VERO se la riga sta sulla curva ottenuta tendendo un filo sopra i punti "
                      "CAPEX-autosufficienza: lungo questi punti il costo per punto cresce sempre; FALSO = efficiente ma "
                      "conviene saltarla.")
    r = scrivi_tabella(ws, 4, A20["frontiera"], fmt_fr, A20["titolo"])
    scrivi_tabella(ws, r, ACL["frontiera"], fmt_fr, ACL["titolo"])

    # ---- riepiloghi
    for nome, A in [("Riepilogo_20anni", A20), ("Riepilogo_anno_cliente", ACL)]:
        rp = A["riepilogo"]
        tabella(nome, rp, f"Tutte le configurazioni - {A['titolo']}",
                "Energie in MWh/anno; percentuali riferite alla produzione FV (autoconsumi, immissione) o ai consumi "
                "(autosufficienza, prelievo); importi in €.",
                {**{c: pct for c in rp.columns if c.endswith("pct")},
                 **{c: eur for c in rp.columns if c.startswith(("CAPEX", "VAN", "risparmio", "ricavi", "incentiv", "costi", "costo",
                                                                 "beneficio", "arbitraggio_a"))},
                 **{c: "0.00" for c in rp.columns if c.startswith("punteggio_")}})

    # ---- matrici (percentuali + economiche), blocco 20 anni sopra e anno cliente sotto
    note_eco = {"VAN": ("VAN sui 20 anni simulati", f"VAN semplificato: beneficio dell'anno cliente costante per {VITA_UTILE} anni"),
                "PbP": ("payback semplice sui flussi simulati", "payback semplice = CAPEX / beneficio netto dell'anno cliente"),
                "PbP attualizzato": ("payback attualizzato sui flussi simulati", "payback attualizzato con beneficio costante")}
    for nome, col, descr, fmt, verso in INDICATORI_MATRICI:
        ws = nuovo_foglio(nome, nome, f"{descr}. Tasso di attualizzazione {TASSO_ATTUALIZZAZIONE:.1%}."
                          if nome in note_eco else descr)
        n20, ncl = note_eco.get(nome, ("media sulla vita utile", "dati del cliente così come forniti"))
        r = blocco_matrice(ws, 4, f"{A20['titolo']} - {n20}", A20["matrici"][nome], fmt, verso, A20["ottimo"])
        if nome != "CAPEX":                       # il CAPEX non dipende dall'analisi
            blocco_matrice(ws, r, f"{ACL['titolo']} - {ncl}", ACL["matrici"][nome], fmt, verso, ACL["ottimo"])
        ws.column_dimensions["A"].width = 26
        for j in range(2, 2 + A20["matrici"][nome].shape[1]):
            ws.column_dimensions[get_column_letter(j)].width = 9

    # ---- tabelle di dettaglio
    if len(marg_fv):
        tabella("Marginale_FV", marg_fv, f"Aumento della taglia FV a parità di BESS - {A20['titolo']}",
                "Ogni riga confronta una taglia con quella precedente. ΔVAN > 0: i kWp in più si ripagano.",
                {c: eur for c in marg_fv.columns if "€" in c})
    if len(marg_bess):
        tabella("Marginale_BESS", marg_bess, f"Aumento della capacità BESS a parità di FV - {A20['titolo']}",
                "Ogni riga confronta una capacità con quella precedente.", {c: eur for c in marg_bess.columns if "€" in c})
    if len(confronti):
        tabella("Confronti", confronti, f"Confronti tra configurazioni - {A20['titolo']}", "Differenza = A - B")
    tabella("Dettaglio_annuale", fl20, f"{A20['titolo']}: FV {kpi20['FV_kWp']:g} kWp + BESS {kpi20['BESS_kWh']:g} kWh",
            "Flussi energetici (kWh) ed economici (€) anno per anno: costo dell'energia senza e con impianto, ricavi, costi.",
            {**{c: eur for c in fl20.columns if c.endswith(("_kWh", "_EUR"))},
             "autoconsumo_pct": pct, "autosufficienza_pct": pct, "SoH_fine_anno": pct})
    tabella("Bilancio_mensile_cliente", bil_mensile, f"Bilancio mensile - {ACL['titolo']}",
            "Configurazione di dettaglio dell'anno cliente. Energie in kWh.",
            {**{c: eur for c in bil_mensile.columns if c.endswith("kWh")}, **{c: pct for c in bil_mensile.columns if c.endswith("%")}})
    tabella("Dimensionamento_BESS", dim_bess, f"Consumi a FV fermo e capacità BESS indicativa - {ACL['titolo']}",
            "capacità nominale = energia / ((SoC max - SoC min) x rendimento di scarica); colonna fine vita: già divisa per il SoH di fine vita.",
            {"energia_kWh": eur, "capacita_nominale_kWh": eur, "capacita_nominale_fine_vita_kWh": eur})
    par = pd.DataFrame([(k, json.dumps(globals()[k], ensure_ascii=False) if isinstance(globals()[k], (list, dict, tuple))
                         else globals()[k]) for k in NOMI_PARAMETRI], columns=["parametro", "valore"])
    ws = tabella("Parametri", par, "Parametri usati in questa analisi")
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 34, 90
    wb.save(path)


# #####################################################################################
#  12. RELAZIONE (Word) - analisi "anno cliente"
# #####################################################################################
# Relazione tecnica sull'anno di dati del cliente (senza la simulazione a 20 anni): dati di ingresso,
# metodo, risultati della griglia, scelta e motivazione della configurazione ottima, dettaglio.
# Times New Roman 11, interlinea 1,15, tutto nero, nessuna intestazione e piè di pagina.
# Se FILE_MASCHERINA esiste, la sua prima pagina fa da copertina (da compilare in Word con i dati di commessa).
_NOTA_ANTEPRIMA = None                  # uso interno: testo di avviso in testa alla relazione (prove di impaginazione)


def _it(x, dec=0, pct=False):
    """Numero in formato italiano (1.234,5); pct=True per le frazioni (0,6 -> 60,0%)."""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "n.d."
    if pct:
        x = x * 100
    s = f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + ("%" if pct else "")


MESI_IT = ["gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto", "settembre",
           "ottobre", "novembre", "dicembre"]


def _mese(m, breve=False):
    """'2026-07' -> 'luglio 2026' (o 'lug 2026')."""
    if m == "TOTALE":
        return m
    a, n = m.split("-")
    nome = MESI_IT[int(n) - 1]
    return f"{nome[:3] if breve else nome} {a}"


def _nomi_criteri():
    """Nomi in italiano corrente degli ottimi (Excel, grafici, relazione, business plan)."""
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    cop = "copertura dei consumi" if dist else "autosufficienza"
    d = {"assoluto": "Ottimo assoluto", "finanziario": "Ottimo finanziario", "energetico": "Ottimo energetico",
         "prudente": "Ottimo prudente", "autosufficienza": f"Massima {cop}", "van": "Massimo VAN",
         "pbp": "Minimo tempo di ritorno", "capex": "Minimo investimento",
         "min_immessa": "Minima energia immessa non condivisa" if dist else "Minima energia immessa in rete",
         "ginocchio": f"Equilibrio investimento/{cop}",
         "target": f"{cop[0].upper() + cop[1:]} richiesta ({_it(AUTOSUFFICIENZA_TARGET, 0, pct=True)})"}
    for c in (OTTIMI_PERSONALIZZATI or {}):
        d.setdefault(c, f"Ottimo '{c}'")
    return d


def _descrizione_criterio(c, cop, breve=False):
    """Frase che spiega come è scelta la configurazione dal criterio c (cop = 'autosufficienza' o 'copertura...')."""
    nomi_m = {"capex": "investimento minimo", "autosufficienza": f"{cop} massima", "pbp": "tempo di ritorno minimo",
              "van": "valore attuale netto massimo", "immessa_non_condivisa": "minima energia immessa non condivisa",
              "autoconsumo": "massima quota di produzione consumata"}
    comb = ottimi_combinati()
    if c in comb:
        p = {m: w for m, w in comb[c].items() if w}
        uguali = len(set(p.values())) == 1
        elenco = ", ".join(nomi_m.get(m, m) + ("" if uguali else f" (peso {_it(w, 1 if w % 1 else 0)})") for m, w in p.items())
        return (f"come il miglior compromesso tra {elenco}" + (", con uguale importanza" if uguali and len(p) > 1 else "")
                + ("" if breve else ": ogni indicatore è riportato su una scala da 0 (la configurazione accettabile "
                                    "peggiore) a 1 (la migliore) e si sceglie la configurazione con la media pesata più alta"))
    return {"autosufficienza": f"come quella con la {cop} più alta",
            "van": "come quella con il valore attuale netto più alto",
            "pbp": "come quella con il tempo di ritorno più breve",
            "capex": "come quella con l'investimento più basso",
            "min_immessa": "come quella che immette in rete meno energia senza premio",
            "ginocchio": f"nel punto in cui la curva investimento-{cop} cambia pendenza: fino a quel punto ogni euro "
                         f"investito produce un aumento consistente della {cop}, oltre il beneficio di ogni euro "
                         "aggiuntivo si riduce sensibilmente",
            "target": f"come la meno costosa che raggiunge una {cop} del {_it(AUTOSUFFICIENZA_TARGET, 0, pct=True)}"}[c]


def grafici_relazione(A):
    """Grafici SEMPLICI per la relazione (anno cliente, configurazione di dettaglio): nomi in italiano corrente,
    colori fissi, niente sigle tecniche. Salvati in output/grafici_anno_cliente/per_relazione/.
    Ritorna {chiave: percorso}."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    cartella = os.path.join(A["cartella"], "per_relazione")
    os.makedirs(cartella, exist_ok=True)
    sc, r, bil, det = A["sc"], A["r"], A["bilancio"], A["dettaglio"]
    crit, fr, g = A["criteri"], A["frontiera"], A["g"]
    mesi = bil[bil.mese != "TOTALE"].reset_index(drop=True)
    etich = [f"{MESI_IT[int(m.split('-')[1]) - 1][:3]} {m[2:4]}" for m in mesi.mese]
    GIALLO, VERDE, GRIGIO, BLU, ARANCIO, AZZURRO = "#f2c230", "#2e8b57", "#9aa5b1", "#2f6db5", "#d35400", "#7fb3ff"
    fls = A["fl"]
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    vent = len(fls) > 1                                      # analisi a 20 anni: ciambelle sul totale dell'intero periodo
    if vent:
        tot = fls[["consumo_kWh", "produzione_kWh", "autoconsumo_diretto_kWh", "autoconsumo_bess_kWh",
                   "prelievo_kWh", "immissione_kWh"]].sum()
    else:
        tot = bil[bil.mese == "TOTALE"].iloc[0]
    arb_tot = fls.scarica_arbitraggio_kWh.sum() if vent else tot.arbitraggio_kWh      # consumi coperti dall'arbitraggio
    ARB = "#a569bd"
    out = {}
    tag = f"{det[0]:g} kWp" + (f" + {det[1]:g} kWh di accumulo" if det[1] > 0 else "")
    nomi = _nomi_criteri()
    mille = FuncFormatter(lambda x, _: f"{x:,.0f}".replace(",", "."))
 
    def salva(fig, chiave):
        f = os.path.join(cartella, chiave + ".png")
        fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)
        out[chiave] = f
 
    with plt.rc_context({"font.size": 12, "axes.grid": False, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.titlesize": 13, "axes.titleweight": "bold"}):
        # R1 - consumi, produzione e energia fornita dalla batteria, mese per mese
        fig, ax = plt.subplots(figsize=(10, 4.8))
        x = np.arange(len(mesi))
        con_b = (mesi.autoconsumo_bess_kWh > 0).any()
        nb = 3 if con_b else 2
        w = 0.8 / nb
        off = (np.arange(nb) - (nb - 1) / 2) * w
        ax.bar(x + off[0], mesi.consumo_kWh / 1000, w, color=BLU, label="Consumi")
        ax.bar(x + off[1], mesi.produzione_kWh / 1000, w, color=ARANCIO, label=f"Produzione del fotovoltaico ({det[0]:g} kWp)")
        if con_b:
            ax.bar(x + off[2], mesi.autoconsumo_bess_kWh / 1000, w, color=VERDE,
                   label=f"Energia fornita dalla batteria ({det[1]:g} kWh)")
        ax.set_xticks(x, etich)
        ax.set_ylabel("Energia del mese [MWh]")
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=nb, fontsize=10.5)
        ax.set_title("Consumi, produzione del fotovoltaico e batteria, mese per mese" + (" (primo anno simulato)" if vent else ""))
        salva(fig, "R1_consumi_e_produzione_mensili")
 
        # R2 - origine dei consumi e destinazione della produzione
        if dist:                                              # autoconsumo a distanza: energia condivisa e premio
            td = fls[["consumo_kWh", "produzione_kWh", "energia_condivisa_kWh", "energia_immessa_totale_kWh",
                      "condivisa_premio_produttore_kWh", "condivisa_premio_sociale_kWh"]].sum()
            cons, prod = td.consumo_kWh, td.produzione_kWh
            v1 = [td.energia_condivisa_kWh, arb_tot, max(cons - td.energia_condivisa_kWh - arb_tot, 0)]
            e1 = ["Coperti con energia condivisa", "Coperti dall'accumulo con energia acquistata (arbitraggio)",
                  "Non coperti dall'impianto"]
            c1 = [GIALLO, ARB, GRIGIO]
            v2 = [td.condivisa_premio_produttore_kWh, td.condivisa_premio_sociale_kWh,
                  max(td.energia_immessa_totale_kWh - td.energia_condivisa_kWh, 0),
                  max(prod - td.energia_immessa_totale_kWh, 0)]
            e2 = ["Condivisa - premio al produttore", "Condivisa - premio per finalità sociali", "Immessa, non condivisa",
                  "Perdite (batteria e conversioni)"]
            c2 = [GIALLO, "#e67e22", AZZURRO, "#d5d8dc"]
            t1, t2 = "Consumi coperti con energia condivisa", "Dove va l'energia prodotta (tutta immessa in rete)"
        else:
            cons, prod = tot.consumo_kWh, tot.produzione_kWh
            v1 = [tot.autoconsumo_diretto_kWh, tot.autoconsumo_bess_kWh, arb_tot, tot.prelievo_kWh]
            e1 = ["Coperto subito dal fotovoltaico", "Coperto dalla batteria", "Coperto dalla batteria con energia acquistata "
                  "(arbitraggio)", "Preso dalla rete"]
            c1 = [GIALLO, VERDE, ARB, GRIGIO]
            perdite = max(prod - tot.autoconsumo_diretto_kWh - tot.autoconsumo_bess_kWh - tot.immissione_kWh, 0)
            v2 = [tot.autoconsumo_diretto_kWh, tot.autoconsumo_bess_kWh, tot.immissione_kWh, perdite]
            e2 = ["Consumata subito", "Consumata in seguito, tramite la batteria", "Venduta alla rete", "Perdite (batteria e conversioni)"]
            c2 = [GIALLO, VERDE, AZZURRO, "#d5d8dc"]
            t1, t2 = "Da dove arriva l'energia che consumate", "Dove va l'energia prodotta dal fotovoltaico"
        fig, ax = plt.subplots(1, 2, figsize=(11.5, 5.8))
        for a, v, e, c, titolo_, centro in [(ax[0], v1, e1, c1, t1, f"{cons / 1000:,.0f} MWh\nconsumati".replace(",", ".")),
                                            (ax[1], v2, e2, c2, t2, f"{prod / 1000:,.0f} MWh\nprodotti".replace(",", "."))]:
            tieni = [i for i, x_ in enumerate(v) if x_ > 0.004 * sum(v)]
            w, _, _ = a.pie([v[i] for i in tieni], colors=[c[i] for i in tieni], startangle=90, counterclock=False,
                            wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2), pctdistance=0.79,
                            autopct=lambda p: f"{p:.0f}%" if p >= 4 else "", textprops=dict(fontsize=12, fontweight="bold"))
            a.text(0, 0, centro, ha="center", va="center", fontsize=12)
            a.set_title(titolo_, fontsize=12.5, fontweight="bold")
            a.legend(w, [e[i] for i in tieni], loc="upper center", bbox_to_anchor=(0.5, 0.02), frameon=False, fontsize=11)
        fig.suptitle(f"Configurazione proposta: {tag}" + (f" - totale dei {len(fls)} anni simulati" if vent else ""),
                     fontsize=12, y=1.0)
        salva(fig, "R2_origine_e_destinazione_energia")
 
        # R3 - copertura dei consumi mese per mese
        fig, ax = plt.subplots(figsize=(10, 5.2))
        d_, b_, p_ = mesi.autoconsumo_diretto_kWh / 1000, mesi.autoconsumo_bess_kWh / 1000, mesi.prelievo_kWh / 1000
        ax.bar(x, d_, 0.65, color=GIALLO, label="Coperto subito dal fotovoltaico")
        if (b_ > 0).any():
            ax.bar(x, b_, 0.65, bottom=d_, color=VERDE, label="Coperto dalla batteria")
        a_ = mesi.arbitraggio_kWh / 1000
        if (a_ > 0).any():
            ax.bar(x, a_, 0.65, bottom=d_ + b_, color=ARB, label="Coperto con l'arbitraggio")
        ax.bar(x, p_, 0.65, bottom=d_ + b_ + a_, color=GRIGIO, label="Preso dalla rete")
        for i, v in enumerate(mesi["autosufficienza %"]):
            ax.text(i, mesi.consumo_kWh.iloc[i] / 1000, f"{v * 100:.0f}%", ha="center", va="bottom", fontsize=11, fontweight="bold")
        ax.set_xticks(x, etich)
        ax.set_ylabel("Consumi del mese [MWh]")
        ax.set_ylim(0, mesi.consumo_kWh.max() / 1000 * 1.12)
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=3)
        ax.set_title("Quanta parte dei consumi è coperta dall'impianto (percentuale sopra ogni barra)")
        salva(fig, "R3_copertura_consumi_mensile")
 
        # R4 - una giornata tipica con poco sole e una con molto sole
        S, Gd = sc.q_anno, sc.giorni_anno
        mese_q = np.repeat(np.asarray(sc.giorni[:Gd].to_period("M").astype(str)), Q_GIORNO)
        scelti = [(mesi.loc[mesi.produzione_kWh.idxmin(), "mese"], "il mese con meno sole"),
                  (mesi.loc[mesi.produzione_kWh.idxmax(), "mese"], "il mese con più sole")]
        scelti.sort(key=lambda t: t[0])
        ore = np.arange(Q_GIORNO) / 4
        fig, ax = plt.subplots(1, 2, figsize=(12, 5.2), sharey=True)
        for a, (mm, nota) in zip(ax, scelti):
            sel = mese_q == mm
            med = lambda y: (y[:S][sel] / DT).reshape(-1, Q_GIORNO).mean(0)
            dirt, prel, imm = med(r["diretto"]), med(r["prelievo"]), med(r["immissione"])
            bess = med(r["scarica"]) if r["soc"] is not None else np.zeros(Q_GIORNO)
            arbq = med(r["scarica_arb"])
            if arb_tot > 0:
                a.stackplot(ore, dirt, bess, arbq, prel, colors=[GIALLO, VERDE, ARB, GRIGIO],
                            labels=["Consumi coperti subito dal fotovoltaico", "Consumi coperti dalla batteria",
                                    "Consumi coperti con l'arbitraggio", "Consumi coperti dalla rete"])
                a.plot(ore, med(r["carica_rete"]), color=ARB, lw=1.4, ls="--", label="Acquisto dalla rete per l'arbitraggio")
            else:
                a.stackplot(ore, dirt, bess, prel, colors=[GIALLO, VERDE, GRIGIO],
                            labels=["Consumi coperti subito dal fotovoltaico", "Consumi coperti dalla batteria", "Consumi coperti dalla rete"])
            a.fill_between(ore, 0, -imm, color=AZZURRO, alpha=.8, label="Energia venduta alla rete")
            a.plot(ore, med(sc.consumi), color=BLU, lw=2, label="Consumi")
            a.plot(ore, med(r["pv"]), color=ARANCIO, lw=2.4, label="Produzione del fotovoltaico")
            a.axhline(0, c="k", lw=.8)
            a.set_xticks(range(0, 25, 3))
            a.set_xlim(0, 24)
            a.set_xlabel("Ora del giorno")
            a.set_title(f"Giornata tipica di {_mese(mm)}\n({nota})", fontsize=12)
            a.yaxis.grid(True, alpha=.3)
        ax[0].set_ylabel("Potenza media [kW]")
        h, lab = ax[0].get_legend_handles_labels()
        fig.legend(h, lab, loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=3, frameon=False, fontsize=11)
        fig.tight_layout()
        salva(fig, "R4_giornata_tipica")
 
        # R5 - quanto spendo e quanta parte dei consumi copro
        fig, ax = plt.subplots(figsize=(10, 5.6))
        ax.scatter(g.CAPEX / 1e3, g.autosufficienza_pct * 100, s=9, c="#d5d8dc", label="Altre configurazioni analizzate", zorder=1)
        f2 = fr.sort_values("CAPEX")
        ax.plot(f2.CAPEX / 1e3, f2.autosufficienza_pct * 100, color="#34495e", lw=2.2, zorder=2,
                label="Massima copertura ottenibile per ogni investimento")
        for j, (c, elenco, scelto) in enumerate(gruppi_ottimi(crit)):
            mk, col, sz = STILI_OTTIMI[j % len(STILI_OTTIMI)]
            ax.scatter(c.CAPEX / 1e3, c.autosufficienza_pct * 100, marker=mk, s=sz * 1.3, c=col, edgecolors="k", zorder=6,
                       label=f"{', '.join(nomi.get(e, e) for e in elenco)}{' (proposta)' if scelto else ''}: "
                             f"{c.FV_kWp:g} kWp" + (f" + {c.BESS_kWh:g} kWh" if c.BESS_kWh > 0 else ""))
        ax.axhline(AUTOSUFFICIENZA_TARGET * 100, color="#8e44ad", ls=":", lw=1.3)
        ax.text(ax.get_xlim()[0], AUTOSUFFICIENZA_TARGET * 100 + 0.8, f" autosufficienza richiesta {AUTOSUFFICIENZA_TARGET * 100:.0f}%",
                color="#8e44ad", fontsize=11, va="bottom")
        ax.xaxis.set_major_formatter(mille)
        ax.set_xlabel("Investimento [migliaia di €]")
        ax.set_ylabel("Quota dei consumi coperta dall'impianto [%]")
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=1, fontsize=10.5)
        ax.set_title("Quanto si spende e quanta parte dei consumi si copre")
        salva(fig, "R5_investimento_e_copertura")
 
        # R6 - come rientra l'investimento negli anni (solo analisi a 20 anni)
        if vent:
            inv = A["kpi"]["CAPEX"]
            anni_ = np.arange(0, len(fls) + 1)
            cum = np.concatenate([[-inv], fls.cumulato_EUR]) / 1e3
            cum_a = np.concatenate([[-inv], fls.cumulato_attualizzato_EUR]) / 1e3
            fig, ax = plt.subplots(figsize=(10, 5.2))
            ax.axhline(0, color="k", lw=1)
            ax.fill_between(anni_, 0, cum, where=cum < 0, color="#f5b7b1", alpha=.7)
            ax.fill_between(anni_, 0, cum, where=cum >= 0, color="#abebc6", alpha=.7)
            ax.plot(anni_, cum, color=VERDE, lw=2.6, marker="o", ms=4, label="Guadagno cumulato, al netto dell'investimento")
            ax.plot(anni_, cum_a, color=BLU, lw=2.2, ls="--",
                    label=f"Come sopra, tenendo conto del valore del denaro nel tempo (tasso {TASSO_ATTUALIZZAZIONE * 100:.0f}%)")
            pb = A["kpi"]["PbP"]
            if not np.isnan(pb):
                ax.axvline(pb, color="#7f8c8d", ls=":", lw=1.5)
                ax.annotate(f"L'investimento rientra\ndopo {pb:.1f} anni".replace(".", ","), (pb, 0),
                            xytext=(pb + 1.0, cum.min() * 0.55), fontsize=12, fontweight="bold",
                            arrowprops=dict(arrowstyle="->", lw=1.5))
            ax.set_xticks(range(0, len(fls) + 1, 2))
            ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}"))
            ax.yaxis.set_major_formatter(mille)
            ax.set_xlabel("Anni di esercizio")
            ax.set_ylabel("Migliaia di €")
            ax.yaxis.grid(True, alpha=.3)
            ax.set_axisbelow(True)
            ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=1, fontsize=10.5)
            ax.set_title("Come rientra l'investimento negli anni")
            salva(fig, "R6_rientro_investimento")

        # R7 - producibilità del fotovoltaico negli anni (solo analisi a 20 anni)
        if vent:
            prod_med = np.mean(list(A["anni_meteo"].values()))          # kWh/kWp medi degli anni meteo PVGIS
            n_ = np.arange(1, len(fls) + 1)
            resa = 1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * (n_ - 1)
            fig, ax = plt.subplots(figsize=(10, 5.2))
            ax.bar(fls.anno, fls.produzione_kWh / 1000, color="#f5cba7", label="Produzione simulata (meteo di ogni anno)")
            ax.plot(fls.anno, det[0] * prod_med * resa / 1000, color=ARANCIO, lw=2.6, marker="o", ms=4,
                    label="Produzione attesa con meteo medio")
            ax.set_ylabel("Produzione annua [MWh]")
            ax.set_ylim(0, (fls.produzione_kWh.max() / 1000) * 1.15)
            ax.yaxis.grid(True, alpha=.3)
            ax.set_axisbelow(True)
            a2 = ax.twinx()
            a2.plot(fls.anno, resa * 100, color="#34495e", lw=1.6, ls="--", label="Resa dei moduli rispetto al nuovo [%]")
            a2.set_ylim(70, 102)
            a2.set_ylabel("Resa dei moduli [%]")
            a2.spines["right"].set_visible(True)
            h1, l1 = ax.get_legend_handles_labels()
            h2, l2 = a2.get_legend_handles_labels()
            ax.legend(h1 + h2, l1 + l2, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=2, fontsize=10.5)
            ax.set_xticks(fls.anno[::2])
            ax.set_title("Producibilità del fotovoltaico negli anni")
            salva(fig, "R7_producibilita_negli_anni")
    return out
 
def _scrivi_docx(blocchi, path):
    """Scrive la relazione. Con python-docx (e FILE_MASCHERINA) usa la libreria; altrimenti usa il
    scrittore interno, che non richiede nulla da installare ma non inserisce la mascherina."""
    try:
        import docx
        docx.Document                                        # python-docx presente
    except (ImportError, AttributeError):
        if FILE_MASCHERINA:
            print("   ! python-docx non installato: la mascherina Erre Energie non può essere inserita come copertina.\n"
                  "     In Word: apri la mascherina e usa Inserisci > Oggetto > Testo da file per aggiungere questa relazione.")
        _scrivi_docx_interno(blocchi, path)
        return
    _scrivi_docx_pydocx(blocchi, path)


def _scrivi_docx_pydocx(blocchi, path):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    NERO = RGBColor(0, 0, 0)

    # ---- documento e stili
    usa_mascherina = bool(FILE_MASCHERINA) and os.path.exists(FILE_MASCHERINA)
    doc = Document(FILE_MASCHERINA) if usa_mascherina else Document()
    if usa_mascherina:
        sez = doc.add_section(WD_SECTION.NEW_PAGE)
        for parte in (sez.header, sez.first_page_header, sez.even_page_header,
                      sez.footer, sez.first_page_footer, sez.even_page_footer):
            parte.is_linked_to_previous = False
            for p in parte.paragraphs:
                for r in p.runs:
                    r.text = ""
            for t in parte.tables:
                t._element.getparent().remove(t._element)
    else:
        sez = doc.sections[0]
    sez.top_margin = sez.bottom_margin = Cm(2.5)
    sez.left_margin = sez.right_margin = Cm(2.2)
    larghezza = sez.page_width - sez.left_margin - sez.right_margin

    def font_stile(stile, grassetto=None, corsivo=False):
        stile.font.name, stile.font.size, stile.font.color.rgb = "Times New Roman", Pt(11), NERO
        stile.font.italic = corsivo
        if grassetto is not None:
            stile.font.bold = grassetto
        rpr = stile.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = rpr.makeelement(qn("w:rFonts"), {})
            rpr.append(rf)
        for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(att), "Times New Roman")
        for att in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            rf.attrib.pop(qn(att), None)
        stile.paragraph_format.line_spacing = 1.15

    font_stile(doc.styles["Normal"])
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)
    for n, liv in (("Heading 1", 1), ("Heading 2", 2)):
        font_stile(doc.styles[n], grassetto=True)
        doc.styles[n].paragraph_format.space_before = Pt(12 if liv == 1 else 8)
        doc.styles[n].paragraph_format.space_after = Pt(6)
        doc.styles[n].paragraph_format.keep_with_next = True

    for b in blocchi:
        if b[0] == "p":
            _, testo, o = b
            p = doc.add_paragraph()
            r = p.add_run(testo)
            r.bold, r.italic = o.get("b", False), o.get("i", False)
            r.font.color.rgb = NERO
            if o.get("c"):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif o.get("j", True):
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if o.get("kn"):
                p.paragraph_format.keep_with_next = True
        elif b[0] == "h":
            h = doc.add_heading(b[1], level=b[2])
            for r in h.runs:
                r.font.color.rgb = NERO
                r.font.name = "Times New Roman"
        elif b[0] == "li":
            doc.add_paragraph(b[1], style="List Bullet")
        elif b[0] == "img":
            doc.add_picture(b[1], width=int(larghezza * b[2]))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.paragraphs[-1].paragraph_format.keep_with_next = True
        elif b[0] == "tab":
            _, intestazioni, righe, larghezze = b
            t = doc.add_table(rows=1 + len(righe), cols=len(intestazioni))
            t.style = "Table Grid"
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            if larghezze:
                t.autofit = False
                for j, w in enumerate(larghezze):
                    t.columns[j].width = Cm(w)
            for i, riga in enumerate([intestazioni] + righe):
                for j, v in enumerate(riga):
                    cella = t.cell(i, j)
                    cella.text = ""
                    p = cella.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 and i > 0 else WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_after = Pt(0)
                    r = p.add_run(str(v))
                    r.bold = i == 0
                    r.font.color.rgb = NERO
                    if larghezze:
                        cella.width = Cm(larghezze[j])
                    if i < len(righe):
                        p.paragraph_format.keep_with_next = True          # tabella non spezzata tra due pagine
                tr_pr = t.rows[i]._tr.get_or_add_trPr()
                tr_pr.append(tr_pr.makeelement(qn("w:cantSplit"), {}))
            doc.add_paragraph()
    doc.save(path)


def _scrivi_docx_interno(blocchi, path):
    """Scrittore .docx senza librerie esterne (solo zipfile): A4, Times New Roman 11, interlinea 1,15, nero,
    nessuna intestazione e piè di pagina. Formattazione applicata direttamente a ogni paragrafo, così il testo
    resta identico anche se inserito in un altro documento (es. la mascherina) con 'Testo da file'."""
    import struct
    import zipfile
    esc = lambda t: str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    FONT = ('<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" '
            'w:eastAsia="Times New Roman"/>')
    LARG_TESTO = 9411                                       # A4 21 cm - 2 x 2,2 cm di margine, in twip (1 cm = 567)
    EMU_CM = 360000

    def run(testo, b=False, i=False):
        return (f'<w:r><w:rPr>{FONT}{"<w:b/>" if b else ""}{"<w:i/>" if i else ""}<w:color w:val="000000"/>'
                f'<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">{esc(testo)}</w:t></w:r>')

    def par(testo, b=False, i=False, jc="both", kn=False, prima=0, dopo=120, num=False, outline=None, lasciti=None):
        ppr = ("<w:keepNext/>" if kn else "") + ('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' if num else "")
        ppr += f'<w:spacing w:before="{prima}" w:after="{dopo}" w:line="276" w:lineRule="auto"/>'
        ppr += '<w:ind w:left="720" w:hanging="360"/>' if num else ""
        ppr += f'<w:jc w:val="{jc}"/>' + (f'<w:outlineLvl w:val="{outline}"/>' if outline is not None else "")
        return f"<w:p><w:pPr>{ppr}</w:pPr>{run(testo, b, i)}</w:p>"

    corpo, media = [], []
    for blocco in blocchi:
        tipo = blocco[0]
        if tipo == "p":
            _, testo, o = blocco
            jc = "center" if o.get("c") else ("both" if o.get("j", True) else "left")
            corpo.append(par(testo, o.get("b", False), o.get("i", False), jc, o.get("kn", False)))
        elif tipo == "h":
            liv = blocco[2]
            corpo.append(par(blocco[1], b=True, jc="left", kn=True, prima=240 if liv == 1 else 160, dopo=120, outline=liv - 1))
        elif tipo == "li":
            corpo.append(par(blocco[1], num=True, dopo=60))
        elif tipo == "img":
            dati = open(blocco[1], "rb").read()
            w_px, h_px = struct.unpack(">II", dati[16:24])
            cx = int(LARG_TESTO / 567 * EMU_CM * blocco[2])
            cy = int(cx * h_px / w_px)
            cy_max = int(22 * EMU_CM)
            if cy > cy_max:
                cx, cy = int(cx * cy_max / cy), cy_max
            n = len(media) + 1
            media.append((f"image{n}.png", dati))
            corpo.append(
                f'<w:p><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="60"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
                f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
                f'<wp:docPr id="{n}" name="Figura {n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/>'
                f'</wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="image{n}.png"/><pic:cNvPicPr/></pic:nvPicPr>'
                f'<pic:blipFill><a:blip r:embed="rIdImg{n}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
                f'</wp:inline></w:drawing></w:r></w:p>')
        elif tipo == "tab":
            _, intestazioni, righe, larghezze = blocco
            nc = len(intestazioni)
            if larghezze:
                cols = [int(w * 567) for w in larghezze]
            elif nc == 2:
                cols = [int(LARG_TESTO * .45), LARG_TESTO - int(LARG_TESTO * .45)]
            else:
                primo = int(LARG_TESTO * .22)
                cols = [primo] + [(LARG_TESTO - primo) // (nc - 1)] * (nc - 1)
            bordo = "".join(f'<w:{l} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                            for l in ("top", "left", "bottom", "right", "insideH", "insideV"))
            xml = (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(cols)}" w:type="dxa"/><w:jc w:val="center"/>'
                   f'<w:tblBorders>{bordo}</w:tblBorders><w:tblLayout w:type="fixed"/>'
                   f'<w:tblCellMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar></w:tblPr>'
                   f'<w:tblGrid>{"".join(f"<w:gridCol w:w=\"{c}\"/>" for c in cols)}</w:tblGrid>')
            for i, riga in enumerate([intestazioni] + righe):
                xml += "<w:tr><w:trPr><w:cantSplit/>" + ("<w:tblHeader/>" if i == 0 else "") + "</w:trPr>"
                for j, v in enumerate(riga):
                    jc = "left" if (j == 0 and i > 0) else "center"
                    xml += (f'<w:tc><w:tcPr><w:tcW w:w="{cols[j]}" w:type="dxa"/></w:tcPr>'
                            + par(v, b=(i == 0), jc=jc, kn=(i < len(righe)), dopo=0) + "</w:tc>")
                xml += "</w:tr>"
            corpo.append(xml + "</w:tbl>")
            corpo.append(par("", dopo=0))

    NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1247" w:bottom="1417" '
            'w:left="1247" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
    document = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{"".join(corpo)}{sect}</w:body></w:document>'
    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
              f'<w:docDefaults><w:rPrDefault><w:rPr>{FONT}<w:color w:val="000000"/><w:sz w:val="22"/><w:szCs w:val="22"/>'
              '<w:lang w:val="it-IT" w:eastAsia="it-IT" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>'
              '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
              '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/>'
              '<w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
              '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
              '</w:styles>')
    numbering = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                 '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                 '<w:numFmt w:val="bullet"/><w:lvlText w:val="&#8226;"/><w:lvlJc w:val="left"/>'
                 '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
                 f'<w:rPr>{FONT}<w:color w:val="000000"/></w:rPr></w:lvl></w:abstractNum>'
                 '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
    rels_doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
                + "".join(f'<Relationship Id="rIdImg{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                          f'Target="media/{nome}"/>' for i, (nome, _) in enumerate(media, 1)) + "</Relationships>")
    ctypes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
              '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
              '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
              '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
              '</Types>')
    rels_root = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                 '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ctypes)
        z.writestr("_rels/.rels", rels_root)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", styles)
        z.writestr("word/numbering.xml", numbering)
        z.writestr("word/_rels/document.xml.rels", rels_doc)
        for nome, dati in media:
            z.writestr(f"word/media/{nome}", dati)


def scrivi_relazione(A, path):
    """Costruisce la relazione come elenco di blocchi (paragrafi, titoli, tabelle, figure) e la scrive in Word.
    Vale per le due analisi (anno cliente e 20 anni) e per le due configurazioni (impianto nel sito o a distanza)."""
    k, g, crit, fr = A["kpi"], A["g"], A["criteri"], A["frontiera"]
    fls = A["fl"]
    fl = fls.iloc[0]
    vent = len(fls) > 1                                      # True = relazione sulla simulazione a 20 anni
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"  # True = autoconsumo a distanza
    n_anni = len(fls)
    anni_txt = f"{ANNO_INIZIO}-{ANNO_INIZIO + n_anni - 1}"
    st, bil, det = A["storico"], A["bilancio"], A["dettaglio"]
    fig_dir = A["cartella"]
    F = grafici_relazione(A)                                 # grafici semplici dedicati alla relazione
    blocchi = []

    import re
    elisione = re.compile(r"\b(il|del|al|dal) (?=(?:8[\d.,]*|11(?:,\d+)?|1(?:,\d+)?)%)")

    def par(testo, grassetto=False, corsivo=False, centrato=False, giustificato=True, kn=False):
        testo = elisione.sub(lambda m: {"il": "l'", "del": "dell'", "al": "all'", "dal": "dall'"}[m.group(1)], testo)
        testo = re.sub(r"\b([Ll])a autosufficienza", r"\1'autosufficienza", testo)
        testo = re.sub(r"\b(della|alla|dalla|nella|sulla) autosufficienza",
                       lambda m: m.group(1)[:-1] + "'autosufficienza", testo)
        testo = re.sub(r"\b([Uu])na autosufficienza", r"\1n'autosufficienza", testo)
        blocchi.append(("p", testo, dict(b=grassetto, i=corsivo, c=centrato, j=giustificato, kn=kn)))

    def titolo(testo, livello=1):
        blocchi.append(("h", testo.upper() if livello == 1 else testo, livello))

    def punto(testo):
        blocchi.append(("li", testo))

    n_fig, n_tab = [0], [0]

    def figura(chiave, didascalia, frazione=1.0):
        f = F.get(chiave) or os.path.join(fig_dir, chiave)
        if not os.path.exists(f):
            return
        n_fig[0] += 1
        blocchi.append(("img", f, frazione))
        par(f"Figura {n_fig[0]} - {didascalia}", corsivo=True, centrato=True)

    def tabella(intestazioni, righe, didascalia, larghezze=None):
        n_tab[0] += 1
        par(f"Tabella {n_tab[0]} - {didascalia}", corsivo=True, centrato=True, kn=True)
        blocchi.append(("tab", intestazioni, righe, larghezze))

    if _NOTA_ANTEPRIMA:
        par(_NOTA_ANTEPRIMA, grassetto=True)
    par("RELAZIONE TECNICO-ECONOMICA", grassetto=True, centrato=True)
    par(("IMPIANTO FOTOVOLTAICO CON SISTEMA DI ACCUMULO" if CON_BESS else "IMPIANTO FOTOVOLTAICO")
        + (" IN AUTOCONSUMO A DISTANZA" if dist else "") + " - VALUTAZIONE DELLA CONFIGURAZIONE OTTIMALE",
        grassetto=True, centrato=True)
    if vent:
        par(f"Simulazione su {n_anni} anni ({anni_txt})", grassetto=True, centrato=True)
    par(f"Sito: {INDIRIZZO or A['sito']}" + (f" - Committente: {COMMITTENTE}" if COMMITTENTE else ""), centrato=True)
    par(f"Data: {date.today():%d/%m/%Y}", centrato=True)

    # ---- valori principali
    E_cons = st.values.sum() / 1000
    tot = bil[bil.mese == "TOTALE"].iloc[0]                  # totali del primo anno (anno cliente o primo anno simulato)
    mesi = bil[bil.mese != "TOTALE"]
    m_max, m_min = mesi.loc[mesi.consumo_kWh.idxmax()], mesi.loc[mesi.consumo_kWh.idxmin()]
    notte = A["dim_bess"]
    notte_media = notte[(notte.base == "consumo notturno") & (notte.statistica == "media")].energia_kWh.iloc[0]
    pun_m, zona_m = A["m_acq"].values.mean() * 1000, A["m_ven"].values.mean() * 1000
    sc_ott = crit[crit.scelto == "<<"].iloc[0]
    con_bess = CON_BESS and det[1] > 0
    arb = con_bess and arbitraggio_attivo() and fls.scarica_arbitraggio_kWh.sum() > 0      # arbitraggio presente
    periodo = f"dal {st.index[0]:%d/%m/%Y} al {st.index[-1]:%d/%m/%Y}"
    f1 = fattori_consumi(1)[0]
    copertura = "copertura dei consumi" if dist else "autosufficienza"

    # ---- 1. premessa
    titolo("1. Premessa e oggetto")
    par(f"La presente relazione riporta la valutazione tecnico-economica di un impianto fotovoltaico"
        f"{', eventualmente abbinato a un sistema di accumulo elettrochimico (BESS),' if CON_BESS else ''} "
        + ("in configurazione di autoconsumo a distanza a beneficio delle utenze " if dist else "a servizio delle utenze ")
        + (f"di {COMMITTENTE}" if COMMITTENTE else "del committente")
        + (f"; l'impianto è situato presso {INDIRIZZO or A['sito']}." if dist else f" presso il sito di {INDIRIZZO or A['sito']}."))
    par((f"L'analisi simula il funzionamento dell'impianto per {n_anni} anni ({anni_txt}), " if vent else
         "L'analisi simula il funzionamento dell'impianto su un anno, ")
        + f"a partire dai consumi misurati e forniti dal committente per il periodo {periodo}, considerando i "
        f"{descrizione_crescita()}. Il bilancio è calcolato con passo di 15 minuti, confrontando {len(g)} diverse "
        f"combinazioni di potenza fotovoltaica{' e capacità di accumulo' if CON_BESS else ''}, con l'obiettivo di "
        "individuare la configurazione migliore per ciascun obiettivo (investimento, "
        + ("quota dei consumi coperta con energia condivisa" if dist else "quota dei consumi coperta dall'impianto (autosufficienza)")
        + ", tempo di ritorno, valore attuale netto, energia immessa " + ("senza premio" if dist else "in rete")
        + ") e quella che meglio li bilancia"
        + (", valutandone la convenienza economica sull'intera vita utile." if vent else ".")
        + (f" È stato considerato un budget massimo di investimento di {_it(BUDGET_CLIENTE_EUR)} €." if BUDGET_CLIENTE_EUR else ""))

    # ---- 2. dati di ingresso
    titolo("2. Dati di ingresso")
    titolo("2.1 Consumi elettrici", 2)
    par(f"I consumi quartorari forniti, sommati su tutti i punti di prelievo presenti, ammontano a {_it(E_cons, 1)} MWh "
        f"nel periodo considerato, con una potenza massima prelevata di {_it(st.values.max() / DT, 1)} kW. "
        f"Il profilo è marcatamente variabile nel corso dell'anno: il mese con i consumi più alti è "
        f"{_mese(m_max.mese)} ({_it(m_max.consumo_kWh / 1000, 1)} MWh), quello con i consumi più bassi {_mese(m_min.mese)} "
        f"({_it(m_min.consumo_kWh / 1000, 1)} MWh)" + (" nel primo anno simulato" if vent else "")
        + f". In media, nelle ore in cui il fotovoltaico non produce, vengono consumati {_it(notte_media, 0)} kWh per "
        "notte: è l'energia che un sistema di accumulo potrebbe fornire spostando la produzione diurna in eccesso.")
    if vent:
        par(f"Per simulare i {n_anni} anni di esercizio i consumi misurati sono stati estesi con un ricampionamento "
            "(bootstrap): ogni giorno simulato riproduce un giorno reale dello stesso tipo (feriale, sabato o festivo) e "
            f"della stessa stagione, scelto a caso tra quelli misurati. Sono stati considerati i {descrizione_crescita()}: "
            f"i consumi annui passano da {_it(fls.consumo_kWh.iloc[0] / 1000, 1)} MWh nel {ANNO_INIZIO} a "
            f"{_it(fls.consumo_kWh.iloc[-1] / 1000, 1)} MWh nel {ANNO_INIZIO + n_anni - 1}.")
    elif abs(f1 - 1) > 1e-9:
        par(f"Ai consumi forniti è applicato un aumento del {_it((f1 - 1) * 100, 0)}%: il consumo simulato è "
            f"{_it(fls.consumo_kWh.iloc[0] / 1000, 1)} MWh.")
    figura("R1_consumi_e_produzione_mensili", "Consumi del cliente, produzione del fotovoltaico ed energia fornita dalla "
                                              "batteria, mese per mese" + (" (primo anno simulato)" if vent else ""))
    figura("01_giornata_media_mensile.png", "Giornata media di ogni mese: i consumi (linea blu) sono coperti dal "
                                            "fotovoltaico (giallo), dalla scarica dell'accumulo (verde) e dalla rete "
                                            "(grigio); la produzione FV è la linea arancione e l'energia eccedente è "
                                            "sotto lo zero")

    titolo("2.2 Producibilità fotovoltaica", 2)
    prod_med = np.mean(list(A["anni_meteo"].values()))
    par(f"La produzione è stimata con il servizio PVGIS della Commissione Europea (banca dati PVGIS-SARAH3), che fornisce "
        f"la produzione oraria storica degli anni {min(A['anni_meteo'])}-{max(A['anni_meteo'])} per le coordinate del sito "
        f"({A['lat']:.4f} N, {A['lon']:.4f} E), considerando l'ombreggiamento dell'orizzonte e perdite di sistema del "
        f"{_it(PERDITE_SISTEMA_PCT, 0)}%; la producibilità media è di {_it(prod_med, 0)} kWh/kWp all'anno. "
        + ((("Per ognuno degli anni simulati si usa il meteo di un anno storico diverso, estratto a caso, per riprodurre la "
             "variabilità reale. " if METEO == "casuale" else "Per tutti gli anni simulati si usa il profilo meteo medio "
             "del periodo storico. ")
            + f"La resa dei moduli diminuisce del {_it(DEGRADO_FV_PRIMO_ANNO * 100, 1)}% nel primo anno e dello "
              f"{_it(DEGRADO_FV_ANNUO * 100, 1)}% ogni anno successivo, come riportato in Figura {n_fig[0] + 1} e in "
              f"Tabella {n_tab[0] + 1}.") if vent else
           f"Al primo anno si applica un degrado dei moduli del {_it(DEGRADO_FV_PRIMO_ANNO * 100, 1)}%."))
    if vent:
        figura("R7_producibilita_negli_anni", f"Produzione annua dell'impianto da {_it(det[0])} kWp: barre con il meteo "
                                              "di ogni anno simulato, linea con il meteo medio; tratteggio: resa dei "
                                              "moduli rispetto al nuovo")
        sel = [y for y in (1, 5, 10, 15, 20, n_anni) if y <= n_anni]
        sel = sorted(set(sel))
        tabella(["Anno di esercizio", "Resa dei moduli", "Producibilità attesa", "Produzione attesa", "Produzione simulata"],
                [[f"{y}° ({ANNO_INIZIO + y - 1})", _it(1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * (y - 1), 1, pct=True),
                  f"{_it(prod_med * (1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * (y - 1)), 0)} kWh/kWp",
                  f"{_it(det[0] * prod_med * (1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * (y - 1)) / 1000, 1)} MWh",
                  f"{_it(fls.produzione_kWh.iloc[y - 1] / 1000, 1)} MWh"] for y in sel],
                "Decadimento della producibilità nel tempo (attesa: meteo medio; simulata: meteo dell'anno)",
                larghezze=[3.4, 2.8, 3.6, 3.2, 3.4])

    titolo("2.3 Prezzi e valorizzazione dell'energia", 2)
    if dist:
        par(f"Nella configurazione di autoconsumo a distanza tutta l'energia prodotta dall'impianto è immessa in rete e "
            f"venduta al prezzo zonale {ZONA_MERCATO} del Mercato del Giorno Prima (GME), con dettaglio quartorario "
            f"(media dell'anno di riferimento {_it(zona_m, 1)} €/MWh)."
            + ((f" Rispetto all'anno di riferimento, il prezzo di vendita varia del "
                f"{_it(VARIAZIONE_PREZZO_VENDITA, 1, pct=True)} all'anno." if VARIAZIONE_PREZZO_VENDITA else
                " Il prezzo di vendita è mantenuto costante per tutto il periodo.") if vent else ""))
        par(f"L'energia condivisa è, ora per ora, il minimo tra l'energia immessa dall'impianto e quella consumata dalle "
            f"utenze del committente. Su di essa è riconosciuto un premio di {_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh: "
            f"il premio relativo all'energia condivisa fino al {_it(QUOTA_PREMIO_PRODUTTORE, 0, pct=True)} dell'energia "
            "immessa resta al produttore, mentre quello relativo alla parte eccedente deve essere destinato a finalità "
            "sociali. Questa seconda quota è erogata ma accantonata a parte: non entra nei flussi di cassa, nel valore "
            "attuale netto né nel tempo di ritorno, ed è riportata separatamente al paragrafo 4.5."
            + (f" Sull'energia condivisa è inoltre considerato un contributo di {_it(CONTRIBUTO_ARERA_EUR_KWH, 4)} €/kWh."
               if CONTRIBUTO_ARERA_EUR_KWH else ""))
    else:
        c = COMPONENTI_ACQUISTO
        par(f"I prezzi sono ricavati dagli esiti del Mercato del Giorno Prima pubblicati dal GME per l'anno di riferimento, "
            f"con dettaglio quartorario. L'energia immessa in rete è valorizzata al prezzo zonale {ZONA_MERCATO} "
            f"(media {_it(zona_m, 1)} €/MWh). L'energia prelevata è valorizzata "
            f"al PUN Index (media {_it(pun_m, 1)} €/MWh) maggiorato delle perdite di rete ({_it(c.get('perdite_rete', 0), 0, pct=True)}) "
            "e delle componenti di fornitura, rete, oneri e imposte."
            + (f" All'energia autoconsumata, direttamente o tramite accumulo, è inoltre riconosciuto un incentivo di "
               f"{_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh." if INCENTIVO_AUTOCONSUMO_EUR_KWH else "")
            + (f" Rispetto all'anno di riferimento, il prezzo di acquisto varia del {_it(VARIAZIONE_PREZZO_ACQUISTO, 1, pct=True)} "
               f"all'anno e quello di vendita del {_it(VARIAZIONE_PREZZO_VENDITA, 1, pct=True)} all'anno." if vent else ""))
        tabella(["Componente", "Valore"],
                [[n.replace("_", " "), _it(v, 0, pct=True) if n == "perdite_rete" else f"{_it(v, 4)} €/kWh"]
                 for n, v in c.items()], "Componenti del prezzo d'acquisto oltre al PUN")
    if arb:
        par("È inoltre considerato l'arbitraggio con l'accumulo installato dietro il contatore del committente: ogni giorno, "
            "noti i prezzi del giorno successivo, l'accumulo acquista energia dalla rete nei quarti d'ora più economici, al "
            "prezzo di acquisto del committente (PUN Index maggiorato delle perdite di rete e delle componenti di fornitura, "
            "rete, oneri e imposte), e la restituisce ai consumi nei quarti d'ora più cari. L'operazione è svolta solo nei "
            f"giorni in cui il prezzo di scarica, ridotto delle perdite dell'accumulo, supera di almeno "
            f"{_it(SPREAD_MINIMO_EUR_MWH, 0)} €/MWh il prezzo medio di carica. L'energia acquistata dalla rete può occupare "
            f"al massimo il {_it(ARBITRAGGIO_QUOTA_CAPACITA, 0, pct=True)} della capacità utile e solo lo spazio non "
            "utilizzato dalla produzione fotovoltaica, che ha sempre la precedenza. Questa energia non è rinnovabile: "
            + ("non è condivisa, non riceve il premio e non concorre alla copertura dei consumi con energia condivisa; "
               if dist else "non riceve incentivi e non concorre all'autoconsumo né all'autosufficienza; ")
            + "il suo valore è la differenza tra il costo dell'energia evitato nei quarti d'ora cari e il costo della carica.")

    if vent:
        titolo("2.4 Ipotesi economiche", 2)
        inv_txt = ""
        if ANNO_SOSTITUZIONE_INVERTER:
            inv_txt = (f" Al {ANNO_SOSTITUZIONE_INVERTER}° anno è prevista la sostituzione degli inverter, con un costo pari "
                       f"al {_it(SOSTITUZIONE_INVERTER_PCT_CAPEX, 0, pct=True)} dell'investimento nel fotovoltaico."
                       if SOSTITUZIONE_INVERTER_PCT_CAPEX is not None else
                       f" Al {ANNO_SOSTITUZIONE_INVERTER}° anno è prevista la sostituzione degli inverter "
                       f"({_it(COSTO_INVERTER_EUR_KWP)} €/kWp).")
        par(f"Il valore attuale netto è calcolato con un tasso di attualizzazione del {_it(TASSO_ATTUALIZZAZIONE, 1, pct=True)}. "
            f"I costi annui di esercizio (manutenzione"
            + (" e assicurazione" if ASSICURAZIONE_PCT_CAPEX else "") + (f") crescono ogni anno del {_it(INFLAZIONE_OPEX, 1, pct=True)}."
                                                                if INFLAZIONE_OPEX else ") restano costanti.")
            + (f" L'accumulo perde capacità con i cicli di carica e scarica e con il tempo; quando la capacità residua scende al "
               f"{_it(SOH_FINE_VITA, 0, pct=True)} viene sostituito, con un costo di sostituzione che si riduce del "
               f"{_it(CALO_PREZZO_BESS_ANNUO, 0, pct=True)} all'anno." if CON_BESS and SOSTITUZIONE_A_FINE_VITA else "")
            + inv_txt)

    # ---- 3. metodo
    titolo("3. Metodo di analisi")
    if dist:
        par("Per ogni quarto d'ora del periodo si confrontano la produzione dell'impianto e i consumi delle utenze. "
            + ("L'accumulo si carica con la produzione eccedente rispetto ai consumi e si scarica quando i consumi superano "
               "la produzione, così da aumentare l'energia condivisa; tutta l'energia in uscita dall'impianto è immessa "
               "in rete." if CON_BESS else "Tutta l'energia prodotta è immessa in rete."))
    else:
        par("Per ogni quarto d'ora del periodo si calcola il bilancio tra produzione e consumi secondo la logica del massimo "
            "autoconsumo: la produzione alimenta prima di tutto i carichi (autoconsumo diretto)"
            + ("; l'eventuale eccedenza carica l'accumulo e solo la parte residua viene immessa in rete; quando la produzione "
               "non basta, i carichi sono alimentati prima dall'accumulo e poi dalla rete." if CON_BESS else
               "; l'eccedenza è immessa in rete e il fabbisogno non coperto è prelevato dalla rete."))
    if CON_BESS:
        par(f"L'accumulo opera tra il {_it(SOC_MIN, 0, pct=True)} e il {_it(SOC_MAX, 0, pct=True)} della capacità, con potenza "
            f"pari a {_it(C_RATE, 1)} volte la capacità (C-rate), rendimento complessivo di carica e scarica del "
            f"{_it(RENDIMENTO_ROUND_TRIP, 0, pct=True)} e accoppiamento lato {ACCOPPIAMENTO_BESS}"
            + (" (inverter ibrido)" if ACCOPPIAMENTO_BESS.upper() == "DC" else " (convertitore dedicato)") + "."
            + (" Nei quarti d'ora più economici l'accumulo si carica anche dalla rete per l'arbitraggio, con lo spazio "
               "lasciato libero dalla produzione fotovoltaica, e nei quarti d'ora più cari copre i consumi prima con "
               "l'energia acquistata e poi con quella prodotta." if arb else ""))
    if vent:
        par(f"Il calcolo è ripetuto per ognuno dei {n_anni} anni, aggiornando ogni anno consumi, prezzi, degrado dei moduli"
            + (" e invecchiamento dell'accumulo" if CON_BESS else "") + ".")
    par(f"Sono state simulate tutte le combinazioni di potenza fotovoltaica da {_it(g.FV_kWp.min())} a {_it(g.FV_kWp.max())} kWp "
        f"(passo {_it(FV_PASSO_KWP)} kWp)"
        + (f" e capacità di accumulo da {_it(g.BESS_kWh.min())} a {_it(g.BESS_kWh.max())} kWh (passo {_it(BESS_PASSO_KWH)} kWh)"
           if CON_BESS else "")
        + f", per un totale di {len(g)} configurazioni. Per ciascuna si calcolano:")
    if dist:
        voci = ["energia condivisa: minimo, ora per ora, tra energia immessa dall'impianto e consumata dalle utenze;",
                "quota di energia condivisa: energia condivisa divisa per la produzione;",
                "copertura dei consumi: energia condivisa divisa per i consumi;",
                "flusso di cassa annuo: vendita di tutta l'energia immessa più la quota del premio che resta al produttore, "
                "al netto dei costi di esercizio e delle sostituzioni;"]
    else:
        voci = ["autoconsumo: quota della produzione utilizzata in sito (direttamente o tramite accumulo);",
                "autosufficienza: quota dei consumi coperta dall'impianto;",
                "flusso di cassa annuo: minore spesa per l'energia acquistata più ricavi dall'energia immessa"
                + (" e incentivo sull'energia autoconsumata" if INCENTIVO_AUTOCONSUMO_EUR_KWH else "")
                + ", al netto dei costi di esercizio e delle sostituzioni;"]
    voci += (["tempo di ritorno semplice: anno in cui i flussi di cassa cumulati recuperano l'investimento;",
              f"valore attuale netto (VAN): somma dei flussi di cassa dei {n_anni} anni, attualizzati al "
              f"{_it(TASSO_ATTUALIZZAZIONE, 1, pct=True)}, meno l'investimento."] if vent else
             ["tempo di ritorno semplice: investimento diviso per il flusso di cassa annuo."])
    for voce in voci:
        punto(voce)
    nome_prop = _nomi_criteri()[CRITERIO_OTTIMO]
    testo = (f"Sono considerate accettabili le configurazioni con tempo di ritorno non superiore a {PBP_MAX_ANNI} anni"
             + (f" e valore attuale netto non inferiore a {_it(VAN_MINIMO_EUR)} €" if vent else "") + ". "
             + (f"Sono escluse inoltre le configurazioni con investimento superiore al budget di {_it(BUDGET_CLIENTE_EUR)} €. "
                if BUDGET_CLIENTE_EUR else "")
             + "Tra le configurazioni accettabili si individua anzitutto la migliore per ogni singolo obiettivo: massima "
             f"{copertura}, massimo valore attuale netto, minimo tempo di ritorno, minimo investimento, minima energia immessa "
             + ("e non condivisa (energia venduta senza premio)" if dist else "in rete") + ". Si cercano poi le configurazioni "
             "che bilanciano più obiettivi insieme: ogni indicatore viene riportato su una scala da 0 (la configurazione "
             "accettabile peggiore) a 1 (la migliore) e si sceglie la configurazione con la media pesata più alta. L'ottimo "
             f"assoluto bilancia investimento, {copertura}, tempo di ritorno e valore attuale netto; l'ottimo finanziario "
             f"valore attuale netto e tempo di ritorno; l'ottimo energetico {copertura} ed energia immessa "
             + ("non condivisa" if dist else "in rete") + "; l'ottimo prudente investimento e tempo di ritorno. ")
    if CRITERIO_OTTIMO in ottimi_combinati():
        testo += (f"La configurazione proposta è quella dell'{nome_prop[0].lower() + nome_prop[1:]}, individuata "
                  f"{_descrizione_criterio(CRITERIO_OTTIMO, copertura, breve=True)}.")
    else:
        testo += (f"La configurazione proposta ({nome_prop[0].lower() + nome_prop[1:]}) è scelta "
                  f"{_descrizione_criterio(CRITERIO_OTTIMO, copertura)}.")
    par(testo)

    # ---- 4. risultati
    titolo("4. Risultati")
    titolo("4.1 Quadro delle configurazioni", 2)
    fv_l = sorted(g.FV_kWp.unique())
    be_l = sorted(g.BESS_kWh.unique())
    sel_fv = sorted({fv_l[int(round(x))] for x in np.linspace(0, len(fv_l) - 1, min(6, len(fv_l)))})
    sel_be = sorted({be_l[int(round(x))] for x in np.linspace(0, len(be_l) - 1, min(6, len(be_l)))})
    if det[0] in fv_l and det[0] not in sel_fv:
        sel_fv = sorted(sel_fv + [det[0]])
    if det[1] in be_l and det[1] not in sel_be:
        sel_be = sorted(sel_be + [det[1]])[-7:]
    M_a, M_p, M_v = A["matrici"]["Autosufficienza %"], A["matrici"]["PbP"], A["matrici"]["VAN"]
    par(f"Le tabelle seguenti riportano, per una selezione delle configurazioni analizzate, la {copertura}, il tempo di "
        "ritorno semplice" + (" e il valore attuale netto." if vent else "."))
    tabella(["FV \\ BESS"] + [f"{_it(b)} kWh" for b in sel_be],
            [[f"{_it(p)} kWp"] + [_it(M_a.loc[p, b], 1, pct=True) for b in sel_be] for p in sel_fv],
            ("Copertura dei consumi con energia condivisa" if dist else "Autosufficienza (quota dei consumi coperta dall'impianto)"))
    tabella(["FV \\ BESS"] + [f"{_it(b)} kWh" for b in sel_be],
            [[f"{_it(p)} kWp"] + [_it(M_p.loc[p, b], 1) for b in sel_be] for p in sel_fv],
            "Tempo di ritorno semplice [anni]")
    if vent:
        tabella(["FV \\ BESS"] + [f"{_it(b)} kWh" for b in sel_be],
                [[f"{_it(p)} kWp"] + [_it(M_v.loc[p, b] / 1000, 0) for b in sel_be] for p in sel_fv],
                f"Valore attuale netto a {n_anni} anni [migliaia di €]")
    titolo("4.2 Configurazioni ottime e scelta della configurazione proposta", 2)
    nomi = _nomi_criteri()
    for n_ in crit.attrs.get("note", []):
        par(n_.replace("Ottimi calcolati", "Le configurazioni ottime sono state quindi calcolate")
            .replace("ottimi cercati", "le configurazioni ottime sono state quindi cercate"), corsivo=True)
    par("La tabella riporta, per ogni obiettivo, la configurazione migliore tra quelle accettabili. Più obiettivi portano "
        "spesso alla stessa configurazione: è un'indicazione della solidità della scelta. La colonna "
        + ("'Immessa non condivisa' riporta l'energia venduta senza premio" if dist else
           "'Immessa in rete' riporta l'energia prodotta e non consumata in sito")
        + (", in media all'anno." if vent else ", nel periodo analizzato."))
    tabella(["Ottimo", "FV [kWp] + accumulo [kWh]" if CON_BESS else "FV [kWp]", "Investimento [€]",
             "Copertura" if dist else "Autosuff.", "Ritorno [anni]"] + (["VAN [€]"] if vent else [])
            + ["Immessa non condivisa [MWh]" if dist else "Immessa in rete [MWh]"],
            [[nomi.get(c.criterio, c.criterio) + (" (proposta)" if c.scelto else ""),
              f"{_it(c.FV_kWp)}" + (f" + {_it(c.BESS_kWh)}" if CON_BESS else ""),
              _it(c.CAPEX), _it(c.autosufficienza_pct, 1, pct=True), _it(c.PbP, 1)]
             + ([_it(c.VAN)] if vent else []) + [_it(c.immissione_MWh, 1)] for _, c in crit.iterrows()],
            "Configurazioni ottime secondo i diversi obiettivi",
            larghezze=([3.6, 2.4, 2.6, 2.0, 1.7, 2.2, 2.1] if vent else [4.2, 2.8, 2.7, 2.3, 2.0, 2.6]))
    minusc = lambda t: t[0].lower() + t[1:]
    coincidenti = [minusc(nomi.get(c, c)) for c in crit[(crit.FV_kWp == sc_ott.FV_kWp) & (crit.BESS_kWh == sc_ott.BESS_kWh)].criterio
                   if c != CRITERIO_OTTIMO]
    if coincidenti:
        par(f"La configurazione proposta ({minusc(nomi[CRITERIO_OTTIMO])}) coincide con: {', '.join(coincidenti)}.")
    if BUDGET_CLIENTE_EUR and not crit.attrs.get("budget_superato"):
        par(f"Tutte le configurazioni della tabella rispettano il budget di {_it(BUDGET_CLIENTE_EUR)} €; "
            f"{int(g.entro_budget.sum())} delle {len(g)} configurazioni analizzate rientrano nel budget.")
    # motivazione
    fr2 = fr.reset_index(drop=True)
    io = fr2.index[(fr2.FV_kWp == sc_ott.FV_kWp) & (fr2.BESS_kWh == sc_ott.BESS_kWh)]
    testo = (f"La configurazione proposta è un impianto fotovoltaico da {_it(sc_ott.FV_kWp)} kWp"
             + (f" con accumulo da {_it(sc_ott.BESS_kWh)} kWh" if sc_ott.BESS_kWh > 0 else " senza accumulo")
             + f": con un investimento di {_it(sc_ott.CAPEX)} € "
             + ("copre con energia condivisa il " if dist else "copre il ")
             + f"{_it(sc_ott.autosufficienza_pct, 1, pct=True)} dei consumi, con un tempo di ritorno di {_it(sc_ott.PbP, 1)} anni"
             + (f" e un valore attuale netto di {_it(sc_ott.VAN)} € su {n_anni} anni." if vent else "."))
    van_max = crit[crit.criterio == "van"].iloc[0]
    if vent and (van_max.FV_kWp, van_max.BESS_kWh) != (sc_ott.FV_kWp, sc_ott.BESS_kWh):
        testo += (f" Rispetto alla configurazione con il massimo valore attuale netto ({_it(van_max.FV_kWp)} kWp"
                  + (f" + {_it(van_max.BESS_kWh)} kWh" if van_max.BESS_kWh > 0 else "")
                  + f"), la proposta rinuncia a {_it(van_max.VAN - sc_ott.VAN)} € di valore attuale netto "
                  + (f"e richiede {_it(sc_ott.CAPEX - van_max.CAPEX)} € di investimento in più"
                     if sc_ott.CAPEX > van_max.CAPEX else f"risparmiando {_it(van_max.CAPEX - sc_ott.CAPEX)} € di investimento")
                  + f", con una {copertura} del {_it(sc_ott.autosufficienza_pct, 1, pct=True)} contro il "
                  f"{_it(van_max.autosufficienza_pct, 1, pct=True)}.")
    if len(io):
        i0 = io[0]
        prima = fr2.loc[1:i0, "costo_marginale_€_per_punto"].dropna()
        dopo = fr2.loc[i0 + 1:i0 + 4, "costo_marginale_€_per_punto"].dropna()
        if len(prima) and len(dopo) and 0 < prima.mean() < dopo.mean():
            rapporto = dopo.mean() / prima.mean()
            testo += (f" Lungo la frontiera efficiente, fino a questa configurazione ogni punto percentuale di {copertura} "
                      f"costa in media {_it(prima.mean())} € di investimento; oltre, il costo sale a circa {_it(dopo.mean())} € "
                      "per punto" + (", cioè l'investimento aggiuntivo rende sensibilmente meno." if rapporto > 1.25 else
                                     f": da qui in avanti ogni ulteriore aumento della {copertura} diventa progressivamente "
                                     "più costoso."))
    par(testo)
    tg = crit[crit.criterio == "target"].iloc[0]
    soglia = _it(AUTOSUFFICIENZA_TARGET, 0, pct=True)
    if tg.autosufficienza_pct < AUTOSUFFICIENZA_TARGET:
        max_tot = g.autosufficienza_pct.max()
        par(f"Una {copertura} del {soglia} non è raggiungibile con le configurazioni accettabili: la massima ottenibile "
            f"è il {_it(tg.autosufficienza_pct, 1, pct=True)}, con {_it(tg.FV_kWp)} kWp"
            + (f" e {_it(tg.BESS_kWh)} kWh" if tg.BESS_kWh > 0 else "") + f" ({_it(tg.CAPEX)} €)"
            + (f"; considerando anche le configurazioni con tempo di ritorno superiore a {PBP_MAX_ANNI} anni si arriva al "
               f"{_it(max_tot, 1, pct=True)}." if max_tot > tg.autosufficienza_pct + 1e-4 else ".")
            + " Il limite dipende dalla distribuzione dei consumi: quelli serali e notturni e quelli dei mesi meno soleggiati "
              f"richiederebbero accumuli e potenze molto superiori, con un costo per punto di {copertura} non giustificato.")
    elif sc_ott.autosufficienza_pct >= AUTOSUFFICIENZA_TARGET:
        testo = f"La configurazione proposta soddisfa la {copertura} richiesta del {soglia}."
        if (tg.FV_kWp, tg.BESS_kWh) != (sc_ott.FV_kWp, sc_ott.BESS_kWh):
            d_cap = sc_ott.CAPEX - tg.CAPEX
            d_pt = (sc_ott.autosufficienza_pct - tg.autosufficienza_pct) * 100
            testo += (f" La configurazione meno costosa che raggiunge la soglia è {_it(tg.FV_kWp)} kWp"
                      + (f" + {_it(tg.BESS_kWh)} kWh" if tg.BESS_kWh > 0 else "")
                      + f" ({_it(tg.CAPEX)} €, {copertura} {_it(tg.autosufficienza_pct, 1, pct=True)}, ritorno "
                      f"{_it(tg.PbP, 1)} anni): la proposta richiede {_it(d_cap)} € in più e guadagna "
                      f"{_it(d_pt, 1)} punti, offrendo un margine rispetto alla soglia richiesta.")
        par(testo)
    else:
        d_cap = tg.CAPEX - sc_ott.CAPEX
        d_pt = (tg.autosufficienza_pct - sc_ott.autosufficienza_pct) * 100
        par(f"La {copertura} richiesta del {soglia} è raggiungibile con {_it(tg.FV_kWp)} kWp"
            + (f" e {_it(tg.BESS_kWh)} kWh di accumulo" if tg.BESS_kWh > 0 else "")
            + f", con un investimento di {_it(tg.CAPEX)} € ({_it(d_cap)} € in più rispetto alla configurazione proposta) "
            f"e un tempo di ritorno di {_it(tg.PbP, 1)} anni: i {_it(d_pt, 1)} punti aggiuntivi costano in media "
            f"{_it(d_cap / max(d_pt, 1e-9))} € ciascuno. Se la soglia del {soglia} è un requisito vincolante, questa è la "
            "configurazione da adottare.")

    titolo("4.3 La configurazione ottima nel dettaglio", 2)
    if tuple(det) != (sc_ott.FV_kWp, sc_ott.BESS_kWh):
        par(f"Di seguito il dettaglio della configurazione indicata per l'analisi: {_it(det[0])} kWp + {_it(det[1])} kWh.")
    righe = [["Potenza fotovoltaica", f"{_it(det[0])} kWp"]]
    if con_bess:
        righe += [["Accumulo", f"{_it(det[1])} kWh"]]
    prod1 = fl.produzione_kWh
    if dist:
        righe += [["Produzione" + (" del primo anno" if vent else " annua"), f"{_it(prod1 / 1000, 1)} MWh"],
                  ["Energia immessa in rete", f"{_it(fl.energia_immessa_totale_kWh / 1000, 1)} MWh"],
                  ["Energia condivisa", f"{_it(fl.energia_condivisa_kWh / 1000, 1)} MWh "
                                        f"({_it(fl.energia_condivisa_kWh / prod1, 1, pct=True)} della produzione)"],
                  ["  di cui con premio al produttore", f"{_it(fl.condivisa_premio_produttore_kWh / 1000, 1)} MWh"],
                  ["  di cui con premio per finalità sociali", f"{_it(fl.condivisa_premio_sociale_kWh / 1000, 1)} MWh"],
                  ["Copertura dei consumi con energia condivisa", _it(fl.energia_condivisa_kWh / fl.consumo_kWh, 1, pct=True)]]
        if con_bess:
            righe += [["Cicli equivalenti dell'accumulo", f"{_it(k['cicli_eq_anno'], 0)} all'anno"]]
        righe += [["Investimento", f"{_it(k['CAPEX'])} €" + (f" (FV {_it(k['CAPEX_FV'])} €, accumulo {_it(k['CAPEX_BESS'])} €)" if con_bess else "")],
                  ["Ricavi dalla vendita dell'energia", f"{_it(fl.ricavi_immissione_EUR)} €/anno"],
                  ["Premio sull'energia condivisa al produttore", f"{_it(fl.incentivo_autoconsumo_EUR)} €/anno"],
                  ["Premio destinato a finalità sociali (escluso dai flussi)", f"{_it(fl.premio_sociale_EUR)} €/anno"],
                  *([["Energia acquistata dalla rete per l'arbitraggio", f"{_it(fl.carica_rete_arbitraggio_kWh / 1000, 1)} MWh/anno"],
                     ["Consumi coperti con l'energia dell'arbitraggio", f"{_it(fl.scarica_arbitraggio_kWh / 1000, 1)} MWh/anno"],
                     ["Margine netto dell'arbitraggio", f"{_it(fl.arbitraggio_EUR)} €/anno"]] if arb else []),
                  ["Costi di esercizio", f"{_it(-fl.opex_EUR)} €/anno"],
                  ["Flusso di cassa del primo anno" if vent else "Flusso di cassa annuo", f"{_it(k['beneficio_anno1'])} €/anno"],
                  ["Tempo di ritorno semplice", f"{_it(k['PbP'], 1)} anni"]]
    else:
        righe += [["Produzione annua", f"{_it(tot.produzione_kWh / 1000, 1)} MWh"],
                  ["Autoconsumo diretto", f"{_it(tot.autoconsumo_diretto_kWh / 1000, 1)} MWh ({_it(k['autoconsumo_diretto_pct'], 1, pct=True)} della produzione)"]]
        if con_bess:
            righe += [["Autoconsumo tramite accumulo", f"{_it(tot.autoconsumo_bess_kWh / 1000, 1)} MWh ({_it(k['autoconsumo_bess_pct'], 1, pct=True)} della produzione)"],
                      ["Cicli equivalenti dell'accumulo", f"{_it(k['cicli_eq_anno'], 0)} all'anno"]]
        righe += [["Energia immessa in rete", f"{_it(tot.immissione_kWh / 1000, 1)} MWh ({_it(k['immissione_pct'], 1, pct=True)} della produzione)"],
                  ["Energia prelevata dalla rete", f"{_it(tot.prelievo_kWh / 1000, 1)} MWh ({_it(k['prelievo_pct'], 1, pct=True)} dei consumi)"],
                  ["Autoconsumo totale", _it(k["autoconsumo_pct"], 1, pct=True)],
                  ["Autosufficienza", _it(k["autosufficienza_pct"], 1, pct=True)],
                  ["Investimento", f"{_it(k['CAPEX'])} €" + (f" (FV {_it(k['CAPEX_FV'])} €, accumulo {_it(k['CAPEX_BESS'])} €)" if con_bess else "")],
                  ["Minore spesa per l'energia acquistata", f"{_it(fl.risparmio_bolletta_EUR)} €/anno"],
                  ["Ricavi da energia immessa", f"{_it(fl.ricavi_immissione_EUR)} €/anno"],
                  *([["Incentivo sull'energia autoconsumata", f"{_it(fl.incentivo_autoconsumo_EUR)} €/anno"]]
                    if INCENTIVO_AUTOCONSUMO_EUR_KWH else []),
                  *([["Energia acquistata dalla rete per l'arbitraggio", f"{_it(fl.carica_rete_arbitraggio_kWh / 1000, 1)} MWh/anno"],
                     ["Consumi coperti con l'energia dell'arbitraggio", f"{_it(fl.scarica_arbitraggio_kWh / 1000, 1)} MWh/anno"],
                     ["Margine netto dell'arbitraggio", f"{_it(fl.arbitraggio_EUR)} €/anno"]] if arb else []),
                  ["Costi di esercizio", f"{_it(-fl.opex_EUR)} €/anno"],
                  ["Flusso di cassa del primo anno" if vent else "Flusso di cassa annuo", f"{_it(k['beneficio_anno1'])} €/anno"],
                  ["Tempo di ritorno semplice", f"{_it(k['PbP'], 1)} anni"]]
    if vent:
        righe += [["Tempo di ritorno attualizzato", f"{_it(k['PbP_attualizzato'], 1)} anni"],
                  [f"Valore attuale netto a {n_anni} anni", f"{_it(k['VAN'])} €"]]
        if con_bess:
            righe += [["Sostituzioni dell'accumulo nel periodo", f"{int(k['sostituzioni_bess'])}"],
                      ["Capacità residua dell'accumulo a fine periodo", _it(k["SoH_finale"], 0, pct=True)]]
    tabella(["Grandezza", "Valore"], righe, "Prestazioni energetiche ed economiche della configurazione ottima "
            + ("(primo anno di esercizio e intero periodo)" if vent else "nel periodo analizzato"), larghezze=[8.6, 8.0])
    if vent:
        figura("R6_rientro_investimento", "Andamento negli anni del flusso di cassa cumulato, al netto dell'investimento: "
                                          "l'investimento è rientrato quando la linea supera lo zero")

    # bilancio mensile
    m_best = mesi.loc[mesi["autosufficienza %"].idxmax()]
    m_worst = mesi.loc[mesi["autosufficienza %"].idxmin()]
    par(f"Nel corso dell'anno la {copertura} varia dal {_it(m_worst['autosufficienza %'], 1, pct=True)} di "
        f"{_mese(m_worst.mese)} al {_it(m_best['autosufficienza %'], 1, pct=True)} di {_mese(m_best.mese)}; la Tabella "
        f"{n_tab[0] + 1} riporta il bilancio mese per mese.")
    if dist:
        tabella(["Mese", "Consumo", "Produzione", "Energia condivisa", "Immessa non condivisa"]
                + (["Coperti da arbitraggio"] if arb else []) + ["Consumi non coperti", "Copertura"],
                [["TOTALE" if m.mese == "TOTALE" else _mese(m.mese, breve=True), _it(m.consumo_kWh / 1000, 1),
                  _it(m.produzione_kWh / 1000, 1), _it(m.energia_condivisa_kWh / 1000, 1), _it(m.immissione_kWh / 1000, 1)]
                 + ([_it(m.arbitraggio_kWh / 1000, 1)] if arb else [])
                 + [_it(m.prelievo_kWh / 1000, 1), _it(m["autosufficienza %"], 1, pct=True)] for _, m in bil.iterrows()],
                "Bilancio mensile [MWh] della configurazione ottima" + (" nel primo anno simulato" if vent else ""),
                larghezze=[2.1, 1.9, 2.1, 2.3, 2.3, 2.1, 2.1, 1.8] if arb else [2.4, 2.2, 2.4, 2.6, 2.6, 2.4, 2.0])
    else:
        tabella((["Mese", "Consumo", "Produz.", "Diretto", "Accumulo", "Arbitr.", "Prelievo", "Immesso", "Autosuff."] if arb else
                 ["Mese", "Consumo", "Produz.", "Autocons. diretto", "Da accumulo", "Prelievo", "Immissione", "Autosuff."]),
                [["TOTALE" if m.mese == "TOTALE" else _mese(m.mese, breve=True), _it(m.consumo_kWh / 1000, 1),
                  _it(m.produzione_kWh / 1000, 1), _it(m.autoconsumo_diretto_kWh / 1000, 1),
                  _it(m.autoconsumo_bess_kWh / 1000, 1)] + ([_it(m.arbitraggio_kWh / 1000, 1)] if arb else [])
                 + [_it(m.prelievo_kWh / 1000, 1), _it(m.immissione_kWh / 1000, 1),
                    _it(m["autosufficienza %"], 1, pct=True)] for _, m in bil.iterrows()],
                "Bilancio mensile [MWh] della configurazione ottima" + (" nel primo anno simulato" if vent else ""),
                larghezze=[2.0, 1.8, 1.8, 1.8, 1.9, 1.7, 1.8, 1.9, 1.9] if arb else None)
    figura("R2_origine_e_destinazione_energia", ("Copertura dei consumi con energia condivisa (a sinistra) e destinazione "
                                                 "dell'energia prodotta (a destra) " if dist else
                                                 "Origine dei consumi (a sinistra) e destinazione dell'energia prodotta "
                                                 "dal fotovoltaico (a destra) ")
           + (f"nei {n_anni} anni simulati" if vent else "nel periodo analizzato"), 0.95)
    figura("R4_giornata_tipica", "Una giornata tipica nel mese con meno sole e in quello con più sole: i consumi sono coperti "
                                 "dal fotovoltaico (giallo), dalla batteria (verde) e dalla rete (grigio); l'energia "
                                 "eccedente è sotto lo zero (azzurro)")

    # ---- 4.4 valorizzazione media dell'energia immessa
    titolo("4.4 Valorizzazione media dell'energia immessa", 2)
    if dist:
        def prezzi(d):
            imm = d.energia_immessa_totale_kWh.sum()
            v, pp, ps = d.ricavi_immissione_EUR.sum(), d.incentivo_autoconsumo_EUR.sum(), d.premio_sociale_EUR.sum()
            return [v / imm * 1000, pp / imm * 1000, (v + pp) / imm * 1000, (v + pp + ps) / imm * 1000]
        p1, pt = prezzi(fls.iloc[[0]]), prezzi(fls)
        al_tetto = abs(pt[1] - QUOTA_PREMIO_PRODUTTORE * INCENTIVO_AUTOCONSUMO_EUR_KWH * 1000) < 0.05
        par("La tabella riporta quanto viene pagata in media ogni unità di energia immessa in rete: il prezzo di vendita "
            "dell'energia, la quota di premio sull'energia condivisa che resta al produttore e il loro totale. Il premio "
            "è riferito a tutta l'energia immessa, anche a quella non condivisa: è quindi il valore medio effettivo di un "
            "MWh prodotto." + (" I valori sull'intero periodo sono medie pesate sull'energia, a prezzi correnti." if vent else "")
            + (f" Poiché l'energia condivisa supera il {_it(QUOTA_PREMIO_PRODUTTORE, 0, pct=True)} dell'energia immessa, il "
               f"premio al produttore raggiunge il suo massimo: {_it(QUOTA_PREMIO_PRODUTTORE, 0, pct=True)} di "
               f"{_it(INCENTIVO_AUTOCONSUMO_EUR_KWH * 1000, 0)} €/MWh, cioè {_it(pt[1], 0)} €/MWh immesso." if al_tetto else ""))
        nomi_p = ["Prezzo medio di vendita dell'energia", "Premio medio al produttore",
                  "Valorizzazione media (energia + premio al produttore)", "Valorizzazione media includendo la quota sociale"]
        tabella(["Voce [€/MWh immesso]", "Primo anno"] + ([f"Media {n_anni} anni"] if vent else []),
                [[n, _it(a, 1)] + ([_it(b, 1)] if vent else []) for n, a, b in zip(nomi_p, p1, pt)],
                "Valorizzazione media dell'energia immessa", larghezze=[9.2, 3.6, 3.6] if vent else [10.6, 4.0])
    else:
        imm1 = fl.immissione_kWh
        par(f"L'energia immessa in rete nel primo anno è venduta in media a "
            f"{_it(fl.ricavi_immissione_EUR / imm1 * 1000 if imm1 else 0, 1)} €/MWh"
            + (f"; sull'intero periodo la media è di {_it(fls.ricavi_immissione_EUR.sum() / fls.immissione_kWh.sum() * 1000, 1)} €/MWh."
               if vent and fls.immissione_kWh.sum() else "."))

    # ---- 4.5 quota sociale
    if dist:
        titolo("4.5 Premio destinato a finalità sociali", 2)
        ps = fls.premio_sociale_EUR
        par(f"Il premio relativo all'energia condivisa eccedente il {_it(QUOTA_PREMIO_PRODUTTORE, 0, pct=True)} dell'energia "
            f"immessa ammonta a {_it(ps.iloc[0])} € nel primo anno"
            + (f" e a {_it(ps.sum())} € complessivi nei {n_anni} anni (in media {_it(ps.mean())} € all'anno)" if vent else "")
            + ". Questa somma è erogata insieme al resto del premio ma deve essere accantonata e destinata a finalità sociali: "
              "per questo non è stata considerata nel valore attuale netto né nel tempo di ritorno.")
        if vent:
            cum = ps.cumsum()
            tabella(["Anno", "Energia condivisa [MWh]", "di cui oltre la soglia [MWh]", "Premio sociale [€]", "Cumulato [€]"],
                    [[str(int(a)), _it(e / 1000, 1), _it(s_ / 1000, 1), _it(p), _it(cc)]
                     for a, e, s_, p, cc in zip(fls.anno, fls.energia_condivisa_kWh, fls.condivisa_premio_sociale_kWh, ps, cum)]
                    + [["TOTALE", _it(fls.energia_condivisa_kWh.sum() / 1000, 1), _it(fls.condivisa_premio_sociale_kWh.sum() / 1000, 1),
                        _it(ps.sum()), ""]],
                    "Premio destinato a finalità sociali anno per anno", larghezze=[2.4, 3.6, 3.8, 3.4, 3.4])

    # ---- 4.6 superficie
    sez = "4.6" if dist else "4.5"
    titolo(f"{sez} Superficie necessaria e schema del campo", 2)
    sup, beta, h_sole = stima_superficie(det[0], A["lat"])
    F.update(disegna_campo(sup, beta, h_sole, os.path.join(fig_dir, "per_relazione")))
    disp = "in verticale" if str(DISPOSIZIONE_MODULI).strip().lower().startswith("vert") else "in orizzontale"
    par(f"Per realizzare l'impianto da {_it(det[0])} kWp servono i moduli indicati in tabella, a seconda della loro potenza. "
        f"Per l'installazione a terra i moduli sono montati su strutture fisse da {MODULI_IN_ALTEZZA} moduli {disp} per "
        f"{MODULI_PER_STRUTTURA} affiancati ({MODULI_IN_ALTEZZA * MODULI_PER_STRUTTURA} moduli per struttura), inclinate "
        f"di {beta:g}° verso sud e distanziate di {_it(DISTANZA_STRUTTURE_M, 1)} m all'interno della stessa fila. "
        + (f"Il passo tra le file è di {_it(DISTANZA_FILE_M, 1)} m. " if DISTANZA_FILE_M else
           f"Il passo tra le file è quello che evita l'ombreggiamento reciproco a mezzogiorno del 21 dicembre, quando il "
           f"sole è più basso ({_it(h_sole, 1)}° sull'orizzonte): passo = L x (cos {beta:g}° + sin {beta:g}° / tan "
           f"{_it(h_sole, 1)}°), con L lunghezza inclinata della struttura (Figura {n_fig[0] + 1}). ")
        + f"Al terreno occupato dalle file si aggiunge il {_it((FATTORE_AREA_TERRA - 1) * 100, 0)}% per viabilità "
        "interna, recinzione, cabine e fasce di rispetto (condizioni medie di favorevolezza del sito). Per "
        f"l'installazione integrata (complanare a coperture o pensiline) si considera l'area dei moduli maggiorata del "
        f"{_it((FATTORE_AREA_INTEGRATO - 1) * 100, 0)}%.")
    tabella(["Modulo", "N. moduli", "Potenza installata", "Passo tra le file", "Ingombro del campo", "Terreno a terra",
             "Superficie integrata"],
            [[f"{x.potenza_modulo_W} W", _it(x.numero_moduli), f"{_it(x.potenza_installata_kWp, 1)} kWp",
              f"{_it(x.passo_file_m, 1)} m", f"{_it(x.larghezza_campo_m)} x {_it(x.profondita_campo_m)} m",
              f"{_it(x.terreno_a_terra_m2)} m² ({_it(x.terreno_a_terra_m2 / 10000, 2)} ha)",
              f"{_it(x.superficie_integrata_m2)} m²"] for x in sup.itertuples()],
            "Numero di moduli e superficie necessaria al variare della potenza del modulo",
            larghezze=[1.7, 1.8, 2.3, 2.0, 2.6, 3.6, 2.6])
    figura("R8_sezione_file", f"Sezione di due file consecutive: con il passo indicato il sole del 21 dicembre a mezzogiorno "
                              f"({_it(h_sole, 1)}°) non proietta ombra sulla fila successiva")
    figura("R9_pianta_campo", "Schema in pianta del campo fotovoltaico a terra per le tre potenze di modulo (strutture "
                              f"da {MODULI_IN_ALTEZZA} x {MODULI_PER_STRUTTURA} moduli; nord in alto)")

    # ---- 4.7 emissioni
    sez = "4.7" if dist else "4.6"
    titolo(f"{sez} Emissioni di CO2 evitate", 2)
    co = emissioni_co2(fls)
    par(f"Le emissioni sono calcolate con il fattore di emissione dei consumi elettrici nazionali "
        f"({_it(FATTORE_EMISSIONE_KGCO2_KWH * 1000, 1)} g CO2/kWh, ISPRA). Senza impianto tutti i consumi sono coperti dalla "
        "rete; con l'impianto resta a carico della rete solo la parte dei consumi non coperta"
        + (" dall'energia condivisa" if dist else "") + ". La differenza è la CO2 equivalente evitata.")
    righe_co = [["Senza impianto", f"{_it(co.senza_impianto_t.iloc[0], 1)} t"] + ([f"{_it(co.senza_impianto_t.sum(), 0)} t"] if vent else []),
                ["Con impianto", f"{_it(co.con_impianto_t.iloc[0], 1)} t"] + ([f"{_it(co.con_impianto_t.sum(), 0)} t"] if vent else []),
                ["CO2 equivalente evitata", f"{_it(co.evitata_t.iloc[0], 1)} t"] + ([f"{_it(co.evitata_t.sum(), 0)} t"] if vent else [])]
    tabella(["Emissioni di CO2 equivalente", "Primo anno"] + ([f"Totale {n_anni} anni"] if vent else []), righe_co,
            "Emissioni di CO2 equivalente associate ai consumi", larghezze=[7.2, 4.4, 4.4] if vent else [9.0, 5.0])

    # ---- 5. conclusioni
    titolo("5. Conclusioni")
    par((f"Sulla base della simulazione su {n_anni} anni dei consumi misurati nel periodo {periodo}" if vent else
         f"Sulla base dei consumi del periodo {periodo}")
        + f" ({descrizione_crescita()}), la soluzione proposta ({_nomi_criteri()[CRITERIO_OTTIMO].lower()}"
        + {"assoluto": f": miglior compromesso tra investimento, {copertura}, tempo di ritorno e valore attuale netto",
           "finanziario": ": miglior compromesso tra valore attuale netto e tempo di ritorno",
           "energetico": f": miglior compromesso tra {copertura} ed energia immessa " + ("non condivisa" if dist else "in rete"),
           "prudente": ": miglior compromesso tra investimento e tempo di ritorno",
           "ginocchio": f": miglior equilibrio tra investimento e {copertura}"}.get(CRITERIO_OTTIMO, "")
        + f") è un impianto fotovoltaico da {_it(sc_ott.FV_kWp)} kWp"
        + (f" abbinato a un accumulo da {_it(sc_ott.BESS_kWh)} kWh" if sc_ott.BESS_kWh > 0 else "")
        + (" in autoconsumo a distanza" if dist else "")
        + f". Con un investimento di {_it(sc_ott.CAPEX)} € l'impianto copre "
        + ("con energia condivisa " if dist else "") + f"il {_it(sc_ott.autosufficienza_pct, 1, pct=True)} dei consumi e "
        f"genera un flusso di cassa di circa {_it(k['beneficio_anno1'])} € " + ("nel primo anno" if vent else "all'anno")
        + f", con un tempo di ritorno semplice di {_it(sc_ott.PbP, 1)} anni"
        + (f" e un valore attuale netto di {_it(k['VAN'])} € su {n_anni} anni." if vent else "."))
    par(("Al premio sull'energia condivisa destinato a finalità sociali vanno complessivamente "
         f"{_it(fls.premio_sociale_EUR.sum())} €" + (f" nei {n_anni} anni" if vent else "") + "; " if dist else "")
        + f"le emissioni di CO2 equivalente evitate sono pari a {_it(co.evitata_t.sum(), 0)} t"
        + (f" nei {n_anni} anni." if vent else " all'anno."))
    par(("Le valutazioni si basano sui consumi del periodo fornito, estesi a " + f"{n_anni} anni" if vent else
         "Le valutazioni si basano sui consumi del periodo fornito")
        + f" con i {descrizione_crescita()}, su "
        + ("un meteo storico variabile di anno in anno, sui prezzi di mercato dell'anno di riferimento con le variazioni "
           "annue indicate" if vent else "un anno meteo rappresentativo e sui prezzi di mercato dell'anno di riferimento")
        + " e sui costi di investimento e di esercizio indicati; non comprendono imposte e agevolazioni fiscali. "
          "Variazioni di questi elementi possono modificare i risultati economici, ma non la logica di scelta della "
          "configurazione.")
    _scrivi_docx(blocchi, path)
    print(f"   Relazione: {path}")


# #####################################################################################
#  14. SUPERFICIE NECESSARIA ED EMISSIONI EVITATE
# #####################################################################################
# Superficie: per ogni potenza di modulo in POTENZE_MODULI si calcola il numero di moduli per la potenza FV indicata.
#   - a terra: file di MODULI_IN_ALTEZZA moduli in verticale, inclinate come la prima falda; il passo tra le file
#     (DISTANZA_FILE_M o, se None, quello che evita l'ombreggiamento a mezzogiorno del 21 dicembre:
#     passo = L x (cos(tilt) + sin(tilt) / tan(h)), con h = 90° - latitudine - 23,44° e L = lunghezza della fila)
#     moltiplicato per la larghezza dei moduli dà l'area occupata, maggiorata di FATTORE_AREA_TERRA
#   - integrato (complanare a coperture o pensiline): area dei moduli x FATTORE_AREA_INTEGRATO
#   - disposizione: strutture da MODULI_IN_ALTEZZA x MODULI_PER_STRUTTURA moduli (DISPOSIZIONE_MODULI), affiancate in file
#     a DISTANZA_STRUTTURE_M; strutture per fila da STRUTTURE_PER_FILA o scelte per il RAPPORTO_CAMPO; disegni in
#     disegna_campo (sezione con la distanza tra le file e pianta del campo per ogni potenza di modulo)
# Emissioni: consumi del cliente x FATTORE_EMISSIONE_KGCO2_KWH (senza impianto) confrontati con la sola energia
#   non coperta dall'impianto x lo stesso fattore (con impianto); la differenza è la CO2 equivalente evitata.
def stima_superficie(kwp, lat):
    """Moduli, disposizione in strutture e file, passo tra le file e superfici per ogni potenza di modulo."""
    beta = next((f["inclinazione"] for f in FALDE if f.get("inclinazione") is not None), 30)
    h = max(90 - abs(lat) - 23.44, 5)
    b = math.radians(beta)
    verticale = str(DISPOSIZIONE_MODULI).strip().lower().startswith("vert")
    righe = []
    for w, (lung, larg) in sorted(POTENZE_MODULI.items()):
        n = int(math.ceil(kwp * 1000 / w))
        lp, lf = (lung, larg) if verticale else (larg, lung)          # lato in pendenza, lato lungo la fila
        L = MODULI_IN_ALTEZZA * lp                                    # lunghezza inclinata della struttura
        passo = DISTANZA_FILE_M or L * (math.cos(b) + math.sin(b) / math.tan(math.radians(h)))
        n_str = int(math.ceil(n / (MODULI_IN_ALTEZZA * MODULI_PER_STRUTTURA)))
        lung_str = MODULI_PER_STRUTTURA * lf
        prof_fila = L * math.cos(b)

        def dimensioni(s):
            nf = int(math.ceil(n_str / s))
            return nf, s * lung_str + (s - 1) * DISTANZA_STRUTTURE_M, (nf - 1) * passo + prof_fila
        if STRUTTURE_PER_FILA:
            s = max(1, min(int(STRUTTURE_PER_FILA), n_str))
        else:                                                         # campo circa RAPPORTO_CAMPO volte più largo che profondo
            s = min(range(1, n_str + 1), key=lambda s_: abs(dimensioni(s_)[1] / dimensioni(s_)[2] - RAPPORTO_CAMPO))
        n_file, larg_campo, prof_campo = dimensioni(s)
        a_mod = n * lung * larg
        righe.append(dict(potenza_modulo_W=w, dimensioni_m=f"{lung:.3f} x {larg:.3f}", numero_moduli=n,
                          potenza_installata_kWp=n * w / 1000, area_moduli_m2=a_mod, passo_file_m=passo,
                          rapporto_copertura=L / passo, lato_pendenza_m=lp, lato_fila_m=lf, strutture=n_str,
                          strutture_per_fila=s, file=n_file, larghezza_campo_m=larg_campo, profondita_campo_m=prof_campo,
                          terreno_a_terra_m2=n / MODULI_IN_ALTEZZA * lf * passo * FATTORE_AREA_TERRA,
                          superficie_integrata_m2=a_mod * FATTORE_AREA_INTEGRATO))
    return pd.DataFrame(righe), beta, h


def disegna_campo(sup, beta, h, cartella):
    """Disegni del campo a terra: sezione con la distanza tra le file e pianta per ogni potenza di modulo."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle
    from matplotlib.collections import PatchCollection
    os.makedirs(cartella, exist_ok=True)
    b = math.radians(beta)
    BLU, TERRA = "#1f3b73", "#eef3e6"
    num = lambda v, d=1: f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    out = {}

    # ---- sezione: due file consecutive, raggio di sole del 21 dicembre a mezzogiorno
    fig, ax = plt.subplots(1, len(sup), figsize=(4.2 * len(sup), 3.6))
    ax = np.atleast_1d(ax)
    for a, x in zip(ax, sup.itertuples()):
        L, z0 = MODULI_IN_ALTEZZA * x.lato_pendenza_m, ALTEZZA_BORDO_INFERIORE_M
        dx, dz = L * math.cos(b), L * math.sin(b)
        for x0 in (0, x.passo_file_m):
            a.plot([x0, x0 + dx], [z0, z0 + dz], color=BLU, lw=5, solid_capstyle="butt")
            a.plot([x0 + dx, x0 + dx], [0, z0 + dz], color="#7f8c8d", lw=1.5)
            a.plot([x0 + dx * 0.15, x0 + dx * 0.15], [0, z0 + dz * 0.15], color="#7f8c8d", lw=1.5)
        # raggio di sole radente sul bordo alto della prima fila: arriva esattamente al bordo basso della seconda
        a.plot([dx, x.passo_file_m], [z0 + dz, z0], color="#e67e22", lw=1.4, ls="--")
        a.text((dx + x.passo_file_m) / 2, z0 + dz / 2 + 0.3, f"sole a {num(h)}°", color="#e67e22", fontsize=9, ha="left")
        a.axhline(0, color="#5d4037", lw=1.5)
        a.annotate("", (0, -0.45), (x.passo_file_m, -0.45), arrowprops=dict(arrowstyle="<->", lw=1.2))
        a.text(x.passo_file_m / 2, -0.95, f"passo {num(x.passo_file_m)} m", ha="center", fontsize=10, fontweight="bold")
        a.text(dx * 0.42, z0 + dz * 0.42 + 0.75, f"{MODULI_IN_ALTEZZA} moduli\n{num(L, 2)} m - {beta:g}°", ha="right", fontsize=8.5)
        a.set_title(f"Moduli da {x.potenza_modulo_W} W", fontsize=11, fontweight="bold")
        a.set_xlim(-0.6, x.passo_file_m + dx + 0.8)
        a.set_ylim(-1.3, z0 + dz + 1.3)
        a.set_aspect("equal")
        a.axis("off")
    fig.tight_layout()
    f = os.path.join(cartella, "R8_sezione_file.png")
    fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    out["R8_sezione_file"] = f

    # ---- pianta: strutture da MODULI_IN_ALTEZZA x MODULI_PER_STRUTTURA moduli, file distanziate del passo
    fig, ax = plt.subplots(len(sup), 1, figsize=(10, 4.3 * len(sup)))
    ax = np.atleast_1d(ax)
    for a, x in zip(ax, sup.itertuples()):
        pm = x.lato_pendenza_m * math.cos(b)                          # ingombro in pianta di un modulo (verso nord)
        lung_str = MODULI_PER_STRUTTURA * x.lato_fila_m
        mod, rimasti = [], x.numero_moduli
        for k in range(x.strutture):
            fila, pos = divmod(k, x.strutture_per_fila)
            x0, y0 = pos * (lung_str + DISTANZA_STRUTTURE_M), fila * x.passo_file_m
            for c in range(MODULI_PER_STRUTTURA):
                for r_ in range(MODULI_IN_ALTEZZA):
                    if rimasti <= 0:
                        break
                    mod.append(Rectangle((x0 + c * x.lato_fila_m, y0 + r_ * pm), x.lato_fila_m, pm))
                    rimasti -= 1
        W, P = x.larghezza_campo_m, x.profondita_campo_m
        a.add_patch(Rectangle((-0.04 * W, -0.06 * P), 1.08 * W, 1.12 * P, color=TERRA, zorder=0))
        a.add_collection(PatchCollection(mod, facecolor=BLU, edgecolor="white", linewidth=0.3, zorder=2))
        a.annotate("", (0, -0.035 * P), (W, -0.035 * P), arrowprops=dict(arrowstyle="<->", lw=1.1))
        a.text(W / 2, -0.055 * P, f"{num(W)} m", ha="center", va="top", fontsize=10)
        a.annotate("", (-0.02 * W, 0), (-0.02 * W, P), arrowprops=dict(arrowstyle="<->", lw=1.1))
        a.text(-0.03 * W, P / 2, f"{num(P)} m", ha="right", va="center", rotation=90, fontsize=10)
        a.annotate("N", xy=(1.02 * W, 0.95 * P), xytext=(1.02 * W, 0.70 * P), ha="center", fontsize=11, fontweight="bold",
                   arrowprops=dict(arrowstyle="-|>", lw=1.5))
        a.set_title(f"Moduli da {x.potenza_modulo_W} W: {x.numero_moduli} moduli ({num(x.potenza_installata_kWp)} kWp) su "
                    f"{x.strutture} strutture da {MODULI_IN_ALTEZZA} x {MODULI_PER_STRUTTURA}, {x.file} file da "
                    f"{x.strutture_per_fila} strutture - passo {num(x.passo_file_m)} m", fontsize=10.5)
        a.set_xlim(-0.12 * W, 1.08 * W)
        a.set_ylim(-0.16 * P, 1.08 * P)
        a.set_aspect("equal")
        a.axis("off")
    fig.tight_layout()
    f = os.path.join(cartella, "R9_pianta_campo.png")
    fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    out["R9_pianta_campo"] = f
    return out


def emissioni_co2(fl):
    """CO2 equivalente [t] anno per anno: senza impianto, con impianto, evitata."""
    f = FATTORE_EMISSIONE_KGCO2_KWH / 1000
    rete = fl.prelievo_kWh + (fl.carica_rete_arbitraggio_kWh if "carica_rete_arbitraggio_kWh" in fl else 0.0)  # arbitraggio = rete
    return pd.DataFrame({"anno": fl.anno, "senza_impianto_t": fl.consumo_kWh * f, "con_impianto_t": rete * f,
                         "evitata_t": (fl.consumo_kWh - rete) * f})


# #####################################################################################
#  13. VALUTAZIONE DELL'ACCUMULO (solo impianti senza BESS)
# #####################################################################################
# Se l'impianto è progettato senza accumulo (CON_BESS = False o None, oppure ACCOPPIAMENTO_BESS = None),
# a fine simulazione il modello verifica se la scelta è sensata e propone un intervallo di capacità da provare:
#   - energia consumata con FV fermo, notte per notte (dati del cliente, da mezzogiorno a mezzogiorno)
#   - tre livelli di accumulo: MINIMO (notti con meno consumi, 10° percentile), MEDIO (media delle notti),
#     MASSIMO (notti con più consumi, 95° percentile: il massimo assoluto è spesso un caso isolato)
#   - capacità nominale = energia della notte / ((SOC_MAX - SOC_MIN) x rendimento di scarica), arrotondata al passo
#     della griglia BESS; per ogni livello: notti coperte per intero e giorni in cui il surplus FV basta a ricaricarlo
#   - ciascun livello è simulato con la stessa potenza FV: punti di autosufficienza guadagnati, investimento in più,
#     beneficio annuo in più (anno cliente), ritorno dell'investimento aggiuntivo e variazione del VAN (20 anni);
#     se il VAN peggiora, il costo dell'accumulo (€/kWh) sotto il quale diventerebbe conveniente
#   - GIUDIZIO: accumulo da prevedere se almeno un livello migliora il VAN e ripaga il costo in più entro PBP_MAX_ANNI;
#     da valutare se è vera solo una delle due condizioni; altrimenti la scelta senza accumulo è corretta.
# Il risultato è stampato a schermo e scritto nel foglio "Valutazione_accumulo" dell'Excel. Sono indicazioni per
# il progettista: per approfondire si imposta CON_BESS = True con BESS_MIN_KWH / BESS_MAX_KWH nell'intervallo proposto.
def valuta_accumulo(A20, ACL, xls):
    global CAPEX_BESS_EUR_KWH
    kwp = ACL["dettaglio"][0]
    pn, pg, _ = analisi_consumi_notturni(ACL["sc"], kwp)
    E = pn.E_notte
    finestra = (SOC_MAX - SOC_MIN) * math.sqrt(RENDIMENTO_ROUND_TRIP)
    passo = BESS_PASSO_KWH if BESS_PASSO_KWH and BESS_PASSO_KWH > 0 else 25
    p95 = pn.P_max.quantile(0.95)
    cons_anno = ACL["sc"].consumi[:ACL["sc"].q_anno].sum()
    k0 = valuta(simula(ACL["sc"], kwp, 0))[0]
    j0 = valuta(simula(A20["sc"], kwp, 0))[0]
    livelli = [("Minimo", "notti con meno consumi (10° percentile)", E.quantile(0.10)),
               ("Medio", "media dei consumi notturni", E.mean()),
               ("Massimo", "notti con più consumi (95° percentile)", E.quantile(0.95))]
    righe = []
    for nome, descr, e in livelli:
        cap = int(math.ceil(e / finestra / passo) * passo) if e > 0 else 0
        if cap <= 0:
            continue
        k1 = valuta(simula(ACL["sc"], kwp, cap))[0]
        r20 = simula(A20["sc"], kwp, cap)
        j1 = valuta(r20)[0]
        d_ben = k1["beneficio_anno1"] - k0["beneficio_anno1"]
        d_cap = k1["CAPEX"] - k0["CAPEX"]
        d_van = j1["VAN"] - j0["VAN"]
        soglia = np.nan
        if d_van < 0:                       # costo €/kWh a cui la variazione di VAN si annulla (relazione lineare)
            c_att = CAPEX_BESS_EUR_KWH
            try:
                CAPEX_BESS_EUR_KWH = 0.0
                d_van0 = valuta(r20)[0]["VAN"] - j0["VAN"]
            finally:
                CAPEX_BESS_EUR_KWH = c_att
            if d_van0 > 0:
                soglia = c_att * d_van0 / (d_van0 - d_van)
        righe.append(dict(livello=nome, criterio=descr, energia_notte_kWh=e, capacita_kWh=cap, potenza_kW=cap * C_RATE,
                          notti_coperte_pct=(E <= e + 1e-9).mean(),
                          giorni_ricarica_completa_pct=(pg.surplus * RENDIMENTO_ROUND_TRIP >= e).mean(),
                          delta_autosufficienza_punti=(k1["autosufficienza_pct"] - k0["autosufficienza_pct"]) * 100,
                          delta_CAPEX_EUR=d_cap, delta_beneficio_anno_EUR=d_ben,
                          ritorno_investimento_aggiuntivo_anni=d_cap / d_ben if d_ben > 0 else np.nan,
                          delta_VAN_20anni_EUR=d_van, costo_BESS_convenienza_EUR_kWh=soglia,
                          cicli_anno=k1["cicli_eq_anno"]))
    tab = pd.DataFrame(righe)

    # ---- giudizio
    if tab.empty:
        giudizio = ("SCELTA CORRETTA: con il FV fermo i consumi sono trascurabili, un accumulo non avrebbe energia da "
                    "fornire.")
    else:
        ok_van = tab.delta_VAN_20anni_EUR > 0
        ok_pbp = tab.ritorno_investimento_aggiuntivo_anni <= PBP_MAX_ANNI
        if (ok_van & ok_pbp).any():
            b = tab[ok_van & ok_pbp].sort_values("delta_VAN_20anni_EUR").iloc[-1]
            giudizio = (f"ACCUMULO DA PREVEDERE: con {_it(b.capacita_kWh)} kWh l'autosufficienza sale di "
                        f"{_it(b.delta_autosufficienza_punti, 1)} punti, l'investimento in più ({_it(b.delta_CAPEX_EUR)} €) "
                        f"rientra in {_it(b.ritorno_investimento_aggiuntivo_anni, 1)} anni e il VAN a {VITA_UTILE} anni "
                        f"migliora di {_it(b.delta_VAN_20anni_EUR)} €.")
        elif (ok_van | ok_pbp).any():
            giudizio = ("DA VALUTARE: l'accumulo soddisfa solo uno dei due criteri (VAN in miglioramento e rientro "
                        f"dell'investimento aggiuntivo entro {PBP_MAX_ANNI} anni). Conviene simulare l'intervallo proposto.")
        else:
            soglie = tab.costo_BESS_convenienza_EUR_kWh.dropna()
            giudizio = ("SCELTA CORRETTA: con i costi attuali nessuna delle taglie proposte ripaga l'investimento "
                        f"aggiuntivo entro {PBP_MAX_ANNI} anni né migliora il VAN."
                        + (f" Un accumulo diventerebbe conveniente con un costo inferiore a circa "
                           f"{_it(soglie.max())} €/kWh (oggi {_it(CAPEX_BESS_EUR_KWH)} €/kWh)." if len(soglie) else ""))
    note = [f"Consumi con FV fermo: {_it(E.sum() / cons_anno, 1, pct=True)} dei consumi annui; per notte da "
            f"{_it(E.min())} a {_it(E.max())} kWh (media {_it(E.mean())} kWh).",
            f"Energia immessa in rete senza accumulo: {_it(k0['immissione_pct'], 1, pct=True)} della produzione FV"
            + (" - surplus scarso: per sfruttare un accumulo servirebbe più potenza FV." if k0["immissione_pct"] < 0.10 else "."),
            f"Picchi di potenza notturni: {_it(p95)} kW (95° percentile); con C-rate {_it(C_RATE, 2)} servono almeno "
            f"{_it(p95 / C_RATE)} kWh per coprirli."]
    if not tab.empty:
        note.append(f"Intervallo consigliato per le prove: da {_it(tab.capacita_kWh.min())} a {_it(tab.capacita_kWh.max())} kWh "
                    f"(CON_BESS = True, BESS_MIN_KWH = {tab.capacita_kWh.min()}, BESS_MAX_KWH = {tab.capacita_kWh.max()}).")

    # ---- schermo
    print(f"\n[9] VALUTAZIONE DELL'ACCUMULO (impianto senza BESS, FV {kwp:g} kWp)")
    for n in note:
        print(f"   {n}")
    for _, x in tab.iterrows():
        rit = f"{x.ritorno_investimento_aggiuntivo_anni:.1f}" if not np.isnan(x.ritorno_investimento_aggiuntivo_anni) else "-"
        print(f"   {x.livello:<8} {x.energia_notte_kWh:6.0f} kWh/notte -> {x.capacita_kWh:5.0f} kWh / {x.potenza_kW:4.0f} kW | "
              f"notti coperte {x.notti_coperte_pct:4.0%} | ricarica completa {x.giorni_ricarica_completa_pct:4.0%} dei giorni | "
              f"autosuff. +{x.delta_autosufficienza_punti:4.1f} punti | CAPEX +{x.delta_CAPEX_EUR / 1e3:4.0f} k€ | "
              f"rientro {rit} anni | VAN {x.delta_VAN_20anni_EUR / 1e3:+5.0f} k€")
    print(f"   GIUDIZIO: {giudizio}")

    # ---- Excel
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        wb = load_workbook(xls)
        ws = wb.create_sheet("Valutazione_accumulo", 0)
        F, FB = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True)
        ws["A1"] = f"Valutazione dell'accumulo - impianto senza BESS, FV {kwp:g} kWp (consumi del cliente)"
        ws["A1"].font = Font(name="Arial", size=12, bold=True)
        ws["A3"], ws["A3"].font = "GIUDIZIO: " + giudizio, FB
        for i, n in enumerate(note, 4):
            ws.cell(i, 1, n).font = F
        r0 = 5 + len(note)
        intest = ["Livello", "Criterio", "Energia per notte [kWh]", "Capacità [kWh]", "Potenza [kW]", "Notti coperte",
                  "Giorni con ricarica completa", "Δ autosufficienza [punti]", "Δ CAPEX [€]", "Δ beneficio anno [€]",
                  "Rientro investimento aggiuntivo [anni]", f"Δ VAN {VITA_UTILE} anni [€]",
                  "Costo BESS di convenienza [€/kWh]", "Cicli/anno"]
        fmt = [None, None, "#,##0", "#,##0", "#,##0", "0%", "0%", "0.0", "#,##0", "#,##0", "0.0", "#,##0", "#,##0", "0"]
        for j, h in enumerate(intest, 1):
            c = ws.cell(r0, j, h)
            c.font, c.fill = FB, PatternFill("solid", fgColor="DDE4EE")
            c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        ws.row_dimensions[r0].height = 45
        for i, x in enumerate(tab.itertuples(index=False), r0 + 1):
            for j, v in enumerate(x, 1):
                v = None if isinstance(v, float) and np.isnan(v) else (v.item() if isinstance(v, np.generic) else v)
                c = ws.cell(i, j, v)
                c.font = F
                if fmt[j - 1]:
                    c.number_format = fmt[j - 1]
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 12, 38
        for j in range(3, len(intest) + 1):
            ws.column_dimensions[ws.cell(r0, j).column_letter].width = 14
        wb.save(xls)
    except Exception as e:
        print(f"   (foglio Valutazione_accumulo non scritto: {e})")
    return tab, giudizio


# #####################################################################################
#  15. BUSINESS PLAN (Word) - configurazione proposta, simulazione a 20 anni
# #####################################################################################
# Secondo documento, con taglio economico-finanziario: sintesi dell'iniziativa, investimento, struttura dei ricavi e
# dei costi, piano dei flussi di cassa anno per anno, indicatori (VAN, TIR, payback, costo medio dell'energia prodotta),
# analisi di sensibilità, confronto con le altre configurazioni ottime, rischi. Stessa formattazione della relazione.
# Ipotesi: investimento interamente con capitale proprio (nessun finanziamento), valori al lordo delle imposte.
# Sensibilità: i flussi sono lineari nei prezzi, quindi ogni scenario si ottiene variando la voce interessata del flusso
# (es. vendita +20% = flusso + 0,20 x ricavi da vendita), senza ripetere la simulazione energetica.
def tir(flussi):
    """Tasso interno di rendimento (flussi[0] = -investimento); NaN se non esiste nell'intervallo -90% / +200%."""
    f = np.asarray(flussi, float)
    van = lambda r: float(np.sum(f / (1 + r) ** np.arange(len(f))))
    lo, hi = -0.9, 2.0
    if van(lo) * van(hi) > 0:
        return float("nan")
    for _ in range(200):
        m = (lo + hi) / 2
        if van(lo) * van(m) <= 0:
            hi = m
        else:
            lo = m
    return (lo + hi) / 2


def indicatori_flussi(flussi_annui, investimento, tasso=None):
    """VAN, TIR, payback semplice e attualizzato da flussi annui (anni 1..n) e investimento iniziale."""
    tasso = TASSO_ATTUALIZZAZIONE if tasso is None else tasso
    f = np.concatenate([[-investimento], np.asarray(flussi_annui, float)])
    sconto = (1 + tasso) ** -np.arange(len(f))
    return dict(VAN=float(np.sum(f * sconto)), TIR=tir(f), PbP=payback(f), PbP_attualizzato=payback(f * sconto))


def scrivi_business_plan(A, path):
    """Business plan della configurazione proposta (analisi a 20 anni)."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    import re
    k, fl, crit = A["kpi"], A["fl"], A["criteri"]
    det = A["dettaglio"]
    n_anni = len(fl)
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    con_bess = CON_BESS and det[1] > 0
    arb = con_bess and arbitraggio_attivo() and fl.scarica_arbitraggio_kWh.sum() > 0
    copertura = "copertura dei consumi" if dist else "autosufficienza"
    nomi = _nomi_criteri()
    cartella = os.path.join(A["cartella"], "per_business_plan")
    os.makedirs(cartella, exist_ok=True)
    F = grafici_relazione(A)                                  # serve il grafico R6 (rientro dell'investimento)
    sconto = (1 + TASSO_ATTUALIZZAZIONE) ** -np.arange(1, n_anni + 1)
    cap = k["CAPEX"]
    co = emissioni_co2(fl)

    # ---- voci del flusso di cassa (€/anno, anni 1..n)
    voci_ricavo = []
    if dist:
        voci_ricavo += [("Vendita dell'energia immessa in rete", fl.ricavi_immissione_EUR),
                        ("Premio sull'energia condivisa (quota al produttore)", fl.incentivo_autoconsumo_EUR)]
    else:
        voci_ricavo += [("Minore spesa per l'energia acquistata", fl.risparmio_bolletta_EUR),
                        ("Vendita dell'energia immessa in rete", fl.ricavi_immissione_EUR)]
        if fl.incentivo_autoconsumo_EUR.abs().sum() > 0:
            voci_ricavo.append(("Incentivo sull'energia autoconsumata", fl.incentivo_autoconsumo_EUR))
    if arb:
        voci_ricavo.append(("Margine dell'arbitraggio con l'accumulo", fl.arbitraggio_EUR))
    ricavi = sum(v for _, v in voci_ricavo)
    opex = -fl.opex_EUR
    sost = -(fl.sost_inverter_EUR + fl.sost_bess_EUR)
    flusso = fl.flusso_EUR
    base = indicatori_flussi(flusso, cap)
    prod_att = (fl.produzione_kWh * sconto).sum()
    lcoe = (cap + ((opex + sost) * sconto).sum()) / prod_att * 1000 if prod_att > 0 else float("nan")
    valore_medio = (ricavi * sconto).sum() / prod_att * 1000 if prod_att > 0 else float("nan")   # ricavi per MWh prodotto

    # ---- analisi di sensibilità (variazioni di una voce alla volta)
    scen = [("Scenario base", flusso, cap, None)]
    scen += [("Prezzo di vendita -20%", flusso - 0.2 * fl.ricavi_immissione_EUR, cap, None),
             ("Prezzo di vendita +20%", flusso + 0.2 * fl.ricavi_immissione_EUR, cap, None)]
    v_acq = fl.risparmio_bolletta_EUR + fl.arbitraggio_EUR
    if v_acq.abs().sum() > 0:
        scen += [("Prezzo di acquisto -20%", flusso - 0.2 * v_acq, cap, None),
                 ("Prezzo di acquisto +20%", flusso + 0.2 * v_acq, cap, None)]
    if fl.incentivo_autoconsumo_EUR.abs().sum() > 0:
        lab = "Premio" if dist else "Incentivo"
        scen += [(f"{lab} -20%", flusso - 0.2 * fl.incentivo_autoconsumo_EUR, cap, None)]
    scen += [("Investimento -10%", flusso, cap * 0.9, None), ("Investimento +10%", flusso, cap * 1.1, None),
             ("Costi di esercizio +20%", flusso - 0.2 * opex, cap, None),
             (f"Tasso di attualizzazione {_it(max(TASSO_ATTUALIZZAZIONE - 0.02, 0) * 100, 0)}%", flusso, cap,
              max(TASSO_ATTUALIZZAZIONE - 0.02, 0)),
             (f"Tasso di attualizzazione {_it((TASSO_ATTUALIZZAZIONE + 0.02) * 100, 0)}%", flusso, cap,
              TASSO_ATTUALIZZAZIONE + 0.02)]
    sens = [(n, indicatori_flussi(f, c, t)) for n, f, c, t in scen]

    # ---- grafici
    out = {}
    mille = FuncFormatter(lambda x, _: f"{x:,.0f}".replace(",", "."))

    def salva(fig, chiave):
        f = os.path.join(cartella, chiave + ".png")
        fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)
        out[chiave] = f

    colori = ["#f2c230", "#2f6db5", "#2e8b57", "#a569bd", "#7fb3ff"]
    with plt.rc_context({"font.size": 12, "axes.grid": False, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.titlesize": 13, "axes.titleweight": "bold"}):
        # B1 ricavi e costi anno per anno
        fig, ax = plt.subplots(figsize=(10, 5.4))
        x = fl.anno.values
        sotto = np.zeros(n_anni)
        for (nome, v), c in zip(voci_ricavo, colori):
            ax.bar(x, v / 1e3, 0.7, bottom=sotto, color=c, label=nome)
            sotto += v.values / 1e3
        ax.bar(x, -opex / 1e3, 0.7, color="#d5d8dc", label="Costi di esercizio")
        if sost.sum() > 0:
            ax.bar(x, -sost / 1e3, 0.7, bottom=-opex / 1e3, color="#922b21", label="Sostituzioni (inverter, accumulo)")
        ax.plot(x, flusso / 1e3, color="black", lw=2, marker="o", ms=4, label="Flusso di cassa netto")
        ax.axhline(0, color="k", lw=.8)
        ax.yaxis.set_major_formatter(mille)
        ax.set_ylabel("Migliaia di €")
        ax.set_xticks(x[::2])
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=2, fontsize=10.5)
        ax.set_title("Ricavi, costi e flusso di cassa anno per anno")
        salva(fig, "B1_ricavi_costi_flussi")

        # B2 sensibilità del VAN
        righe_t = [(n, s["VAN"]) for n, s in sens[1:]]
        fig, ax = plt.subplots(figsize=(10, 0.55 * len(righe_t) + 1.6))
        y = np.arange(len(righe_t))[::-1]
        d = np.array([v - base["VAN"] for _, v in righe_t]) / 1e3
        ax.barh(y, d, color=["#2e8b57" if v >= 0 else "#c0392b" for v in d], height=0.6)
        for yy, v, (_, van) in zip(y, d, righe_t):
            ax.text(v + (0.01 if v >= 0 else -0.01) * max(abs(d).max(), 1), yy, f"{_it(van / 1e3, 0)} k€",
                    va="center", ha="left" if v >= 0 else "right", fontsize=10.5)
        ax.set_yticks(y, [n for n, _ in righe_t])
        ax.axvline(0, color="k", lw=1)
        ax.xaxis.set_major_formatter(mille)
        ax.set_xlabel(f"Variazione del VAN rispetto allo scenario base ({_it(base['VAN'] / 1e3, 0)} k€) [migliaia di €]")
        lim = max(abs(d).max(), 1) * 1.45
        ax.set_xlim(-lim, lim)
        ax.set_title("Sensibilità del valore attuale netto")
        salva(fig, "B2_sensibilita_VAN")

    # ---- documento
    blocchi = []
    elisione = re.compile(r"\b(il|del|al|dal) (?=(?:8[\d.,]*|11(?:,\d+)?|1(?:,\d+)?)%)")

    def par(testo, grassetto=False, corsivo=False, centrato=False, kn=False):
        testo = elisione.sub(lambda m: {"il": "l'", "del": "dell'", "al": "all'", "dal": "dall'"}[m.group(1)], testo)
        blocchi.append(("p", testo, dict(b=grassetto, i=corsivo, c=centrato, j=True, kn=kn)))

    def titolo(testo, livello=1):
        blocchi.append(("h", testo.upper() if livello == 1 else testo, livello))

    def punto(testo):
        blocchi.append(("li", testo))

    n_fig, n_tab = [0], [0]

    def figura(f, didascalia, frazione=1.0):
        if not f or not os.path.exists(f):
            return
        n_fig[0] += 1
        blocchi.append(("img", f, frazione))
        par(f"Figura {n_fig[0]} - {didascalia}", corsivo=True, centrato=True)

    def tabella(intestazioni, righe, didascalia, larghezze=None):
        n_tab[0] += 1
        par(f"Tabella {n_tab[0]} - {didascalia}", corsivo=True, centrato=True, kn=True)
        blocchi.append(("tab", intestazioni, righe, larghezze))

    eur = lambda v: f"{_it(v)} €"
    anni_txt = f"{ANNO_INIZIO}-{ANNO_INIZIO + n_anni - 1}"
    impianto = (f"impianto fotovoltaico da {_it(det[0])} kWp" + (f" con accumulo da {_it(det[1])} kWh" if con_bess else ""))
    if _NOTA_ANTEPRIMA:
        par(_NOTA_ANTEPRIMA, grassetto=True)
    par("BUSINESS PLAN", grassetto=True, centrato=True)
    par(impianto.upper() + (" IN AUTOCONSUMO A DISTANZA" if dist else ""), grassetto=True, centrato=True)
    par(f"Orizzonte di analisi: {n_anni} anni ({anni_txt})", centrato=True)
    par(f"Sito: {INDIRIZZO or A['sito']}" + (f" - Committente: {COMMITTENTE}" if COMMITTENTE else ""), centrato=True)
    par(f"Data: {date.today():%d/%m/%Y}", centrato=True)

    # 1. sintesi
    titolo("1. Sintesi dell'iniziativa")
    par(f"L'iniziativa prevede la realizzazione di un {impianto}"
        + (" in autoconsumo a distanza a beneficio delle utenze " if dist else " a servizio delle utenze ")
        + (f"di {COMMITTENTE}" if COMMITTENTE else "del committente")
        + f", con un investimento di {eur(cap)}. La configurazione ({nomi[CRITERIO_OTTIMO].lower()}) è stata individuata "
        f"nella relazione tecnico-economica tra {len(A['g'])} configurazioni simulate con passo di 15 minuti per "
        f"{n_anni} anni. Nel primo anno l'impianto produce "
        f"{_it(fl.produzione_kWh.iloc[0] / 1000, 0)} MWh, copre "
        + ("con energia condivisa " if dist else "") + f"il {_it(k['autosufficienza_pct'], 1, pct=True)} dei consumi "
        f"(media del periodo) e genera un flusso di cassa di {eur(flusso.iloc[0])}.")
    par(f"Con un tasso di attualizzazione del {_it(TASSO_ATTUALIZZAZIONE, 1, pct=True)} il valore attuale netto è di "
        f"{eur(base['VAN'])}, il tasso interno di rendimento del {_it(base['TIR'], 1, pct=True)} e l'investimento rientra "
        f"in {_it(base['PbP'], 1)} anni ({_it(base['PbP_attualizzato'], 1)} anni tenendo conto del valore del denaro nel tempo).")
    righe = [["Investimento iniziale", eur(cap)],
             ["Ricavi medi annui", f"{eur(ricavi.mean())}/anno"],
             ["Costi medi annui (esercizio e sostituzioni)", f"{eur((opex + sost).mean())}/anno"],
             ["Flusso di cassa medio annuo", f"{eur(flusso.mean())}/anno"],
             [f"Valore attuale netto ({n_anni} anni, tasso {_it(TASSO_ATTUALIZZAZIONE, 1, pct=True)})", eur(base["VAN"])],
             ["Tasso interno di rendimento (TIR)", _it(base["TIR"], 1, pct=True)],
             ["Tempo di ritorno semplice", f"{_it(base['PbP'], 1)} anni"],
             ["Tempo di ritorno attualizzato", f"{_it(base['PbP_attualizzato'], 1)} anni"],
             ["Indice di redditività (VAN / investimento)", _it(base["VAN"] / cap, 2)],
             ["Costo medio dell'energia prodotta (LCOE)", f"{_it(lcoe, 1)} €/MWh"],
             ["Produzione media annua", f"{_it(fl.produzione_kWh.mean() / 1000, 0)} MWh"],
             ["Copertura dei consumi" if dist else "Autosufficienza", _it(k["autosufficienza_pct"], 1, pct=True)],
             [f"CO2 equivalente evitata in {n_anni} anni", f"{_it(co.evitata_t.sum(), 0)} t"]]
    if dist:
        righe.append(["Premio destinato a finalità sociali (fuori dai flussi)", eur(fl.premio_sociale_EUR.sum())])
    tabella(["Indicatore", "Valore"], righe, "Indicatori principali dell'iniziativa", larghezze=[9.6, 7.0])

    # 2. progetto
    titolo("2. Il progetto")
    if dist:
        par("L'impianto immette in rete tutta l'energia prodotta, che è venduta al prezzo zonale del mercato elettrico "
            f"({ZONA_MERCATO}). L'energia condivisa, cioè ora per ora la parte dell'energia immessa che non supera i consumi "
            f"delle utenze del committente, riceve un premio di {_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh: la quota "
            f"relativa all'energia condivisa fino al {_it(QUOTA_PREMIO_PRODUTTORE, 0, pct=True)} dell'energia immessa resta "
            "al produttore ed entra nel piano, quella eccedente è destinata a finalità sociali ed è esclusa dai flussi."
            + (" L'accumulo sposta la produzione delle ore centrali verso la sera e la notte, aumentando l'energia condivisa."
               if con_bess else ""))
    else:
        par("L'energia prodotta alimenta prima di tutto i consumi del sito, riducendo l'energia acquistata dalla rete; "
            "l'eccedenza è venduta al prezzo zonale del mercato elettrico ("
            f"{ZONA_MERCATO})." + (" L'accumulo conserva l'eccedenza delle ore centrali e la restituisce quando la "
                                   "produzione non basta." if con_bess else ""))
    if arb:
        par("L'accumulo svolge inoltre l'arbitraggio dietro il contatore del committente: acquista energia dalla rete nei "
            "quarti d'ora più economici e la usa per i consumi in quelli più cari. Questa energia non riceve premi né "
            f"incentivi; nel primo anno sono acquistati {_it(fl.carica_rete_arbitraggio_kWh.iloc[0] / 1000, 1)} MWh, con un "
            f"margine netto di {eur(fl.arbitraggio_EUR.iloc[0])}.")
    righe = [["Potenza fotovoltaica", f"{_it(det[0])} kWp"]]
    if con_bess:
        righe += [["Accumulo", f"{_it(det[1])} kWh / {_it(det[1] * C_RATE)} kW (accoppiamento {ACCOPPIAMENTO_BESS})"]]
    righe += [["Produzione del primo anno", f"{_it(fl.produzione_kWh.iloc[0] / 1000, 1)} MWh"],
              ["Consumi del committente (primo anno)", f"{_it(fl.consumo_kWh.iloc[0] / 1000, 1)} MWh"]]
    if dist:
        righe += [["Energia condivisa (primo anno)", f"{_it(fl.energia_condivisa_kWh.iloc[0] / 1000, 1)} MWh"],
                  ["Energia immessa non condivisa (primo anno)", f"{_it(fl.immissione_kWh.iloc[0] / 1000, 1)} MWh"]]
    else:
        righe += [["Energia autoconsumata (primo anno)", f"{_it(fl.autoconsumo_totale_kWh.iloc[0] / 1000, 1)} MWh"],
                  ["Energia immessa in rete (primo anno)", f"{_it(fl.immissione_kWh.iloc[0] / 1000, 1)} MWh"]]
    tabella(["Grandezza", "Valore"], righe, "Dati tecnici ed energetici", larghezze=[9.6, 7.0])

    # 3. investimento
    titolo("3. Investimento")
    eur_kwp = float(np.interp(det[0], [c[0] for c in CAPEX_FV_CURVA], [c[1] for c in CAPEX_FV_CURVA]))
    righe = [["Impianto fotovoltaico (chiavi in mano)", f"{_it(det[0])} kWp x {_it(eur_kwp)} €/kWp", eur(det[0] * eur_kwp)],
             ["Progettazione, pratiche, connessione", "", eur(CAPEX_FV_FISSO)]]
    if con_bess:
        righe += [["Sistema di accumulo", f"{_it(det[1])} kWh x {_it(CAPEX_BESS_EUR_KWH)} €/kWh", eur(det[1] * CAPEX_BESS_EUR_KWH)],
                  ["Opere, quadri, pratiche dell'accumulo", "", eur(CAPEX_BESS_FISSO)]]
    righe += [["TOTALE", f"{_it(cap / det[0])} €/kWp complessivi", eur(cap)]]
    par("L'investimento è sostenuto interamente all'avvio, con capitale proprio: il piano non considera finanziamenti, "
        "imposte e agevolazioni fiscali, che possono essere aggiunti in una fase successiva.")
    tabella(["Voce", "Base di calcolo", "Importo"], righe, "Composizione dell'investimento", larghezze=[7.0, 5.6, 4.0])
    sost_anni = [(int(a), -(i + b)) for a, i, b in zip(fl.anno, fl.sost_inverter_EUR, fl.sost_bess_EUR) if (i + b) < 0]
    if sost_anni:
        par("Nel periodo sono previste le seguenti spese straordinarie: "
            + "; ".join(f"{a}: {eur(v)}" for a, v in sost_anni)
            + (" (sostituzione degli inverter e/o dell'accumulo a fine vita, quest'ultima stimata dalla simulazione del "
               "degrado)." if con_bess else " (sostituzione degli inverter)."))

    # 4. ricavi e costi
    titolo("4. Ricavi e costi")
    par("Le voci di ricavo e di costo sono calcolate anno per anno dalla simulazione, con i prezzi e le loro variazioni "
        "annue indicate nella relazione tecnico-economica; gli importi sono a prezzi correnti.")
    righe = [[n, eur(v.iloc[0]), eur(v.sum()), _it(v.sum() / ricavi.sum(), 1, pct=True) if ricavi.sum() else "-"]
             for n, v in voci_ricavo]
    righe += [["Totale ricavi", eur(ricavi.iloc[0]), eur(ricavi.sum()), "100,0%"],
              ["Costi di esercizio (manutenzione" + (", assicurazione" if ASSICURAZIONE_PCT_CAPEX else "") + ")",
               eur(-opex.iloc[0]), eur(-opex.sum()), ""],
              ["Sostituzioni", eur(-sost.iloc[0]), eur(-sost.sum()), ""],
              ["Flusso di cassa", eur(flusso.iloc[0]), eur(flusso.sum()), ""]]
    tabella(["Voce", "Primo anno", f"Totale {n_anni} anni", "Quota dei ricavi"], righe, "Ricavi e costi",
            larghezze=[7.4, 3.0, 3.4, 2.8])
    if dist:
        par(f"Il premio destinato a finalità sociali ammonta a {eur(fl.premio_sociale_EUR.sum())} nei {n_anni} anni: "
            "è erogato insieme al resto del premio ma deve essere accantonato e non è compreso nei ricavi.")
    figura(out.get("B1_ricavi_costi_flussi"), "Ricavi (sopra lo zero), costi (sotto lo zero) e flusso di cassa netto anno "
                                              "per anno")

    # 5. piano dei flussi
    titolo("5. Piano dei flussi di cassa")
    cum, cum_a = np.cumsum(np.concatenate([[-cap], flusso])), np.cumsum(np.concatenate([[-cap], flusso * sconto]))
    righe = [["0", "", "", "", _it(-cap), _it(cum[0]), _it(cum_a[0])]]
    righe += [[f"{i} ({int(a)})", _it(ri), _it(-o), _it(-s_) if s_ else "", _it(f_), _it(c1), _it(c2)]
              for i, (a, ri, o, s_, f_, c1, c2) in enumerate(zip(fl.anno, ricavi, opex, sost, flusso, cum[1:], cum_a[1:]), 1)]
    righe += [["TOTALE", _it(ricavi.sum()), _it(-opex.sum()), _it(-sost.sum()) if sost.sum() else "",
               _it(flusso.sum() - cap), "", ""]]
    tabella(["Anno", "Ricavi", "Costi di esercizio", "Sostituzioni", "Flusso di cassa", "Cumulato", "Cumulato attualizzato"],
            righe, "Piano dei flussi di cassa [€]", larghezze=[2.0, 2.4, 2.4, 2.3, 2.5, 2.5, 2.5])
    figura(F.get("R6_rientro_investimento"), "Flusso di cassa cumulato al netto dell'investimento: l'investimento è "
                                             "rientrato quando la linea supera lo zero")

    # 6. indicatori
    titolo("6. Indicatori di redditività")
    punto(f"Valore attuale netto (VAN): {eur(base['VAN'])}. È la ricchezza generata dall'iniziativa oltre al recupero "
          f"dell'investimento e alla remunerazione del capitale al {_it(TASSO_ATTUALIZZAZIONE, 1, pct=True)} annuo.")
    punto(f"Tasso interno di rendimento (TIR): {_it(base['TIR'], 1, pct=True)}. È il rendimento annuo dell'investimento; "
          "l'iniziativa è conveniente se supera il costo del capitale.")
    punto(f"Tempo di ritorno: {_it(base['PbP'], 1)} anni semplice, {_it(base['PbP_attualizzato'], 1)} anni attualizzato.")
    punto(f"Indice di redditività: {_it(base['VAN'] / cap, 2)} € di valore attuale netto per ogni euro investito.")
    punto(f"Costo medio dell'energia prodotta (LCOE): {_it(lcoe, 1)} €/MWh, rapporto tra investimento più costi attualizzati "
          f"e produzione attualizzata, contro un valore medio dei ricavi di {_it(valore_medio, 1)} €/MWh prodotto "
          "(calcolato allo stesso modo): la differenza è il margine dell'iniziativa per ogni MWh.")

    # 7. sensibilità
    titolo("7. Analisi di sensibilità")
    par("Gli indicatori sono ricalcolati variando una voce alla volta rispetto allo scenario base; le variazioni dei prezzi "
        "si applicano a tutti gli anni del piano.")
    tabella(["Scenario", "VAN", "TIR", "Ritorno semplice", "Ritorno attualizzato"],
            [[n, eur(s["VAN"]), _it(s["TIR"], 1, pct=True), f"{_it(s['PbP'], 1)} anni", f"{_it(s['PbP_attualizzato'], 1)} anni"]
             for n, s in sens], "Sensibilità degli indicatori", larghezze=[5.6, 3.0, 2.2, 2.9, 2.9])
    figura(out.get("B2_sensibilita_VAN"), "Variazione del valore attuale netto nei diversi scenari")
    peggiore = min(sens[1:], key=lambda t: t[1]["VAN"])
    par(f"Lo scenario più sfavorevole tra quelli esaminati è '{peggiore[0].lower()}', con un valore attuale netto di "
        f"{eur(peggiore[1]['VAN'])} e un tempo di ritorno di {_it(peggiore[1]['PbP'], 1)} anni"
        + (": anche in questo caso l'iniziativa resta conveniente." if peggiore[1]["VAN"] > 0 else
           ": in questo caso l'iniziativa non recupera la remunerazione attesa del capitale."))

    # 8. alternative
    titolo("8. Confronto con le altre configurazioni ottime")
    par("La tabella riporta le configurazioni migliori per i diversi obiettivi esaminati nella relazione tecnico-economica, "
        "a confronto con quella proposta.")
    tabella(["Ottimo", "FV [kWp] + accumulo [kWh]" if CON_BESS else "FV [kWp]", "Investimento [€]", "VAN [€]",
             "VAN / investimento", "Ritorno [anni]"],
            [[nomi.get(c.criterio, c.criterio) + (" (proposta)" if c.scelto else ""),
              f"{_it(c.FV_kWp)}" + (f" + {_it(c.BESS_kWh)}" if CON_BESS else ""), _it(c.CAPEX), _it(c.VAN),
              _it(c.VAN / c.CAPEX, 2), _it(c.PbP, 1)] for _, c in crit.iterrows()],
            "Configurazioni ottime a confronto", larghezze=[4.4, 3.0, 2.6, 2.6, 2.2, 1.8])

    # 9. rischi
    titolo("9. Rischi e mitigazioni")
    s_v = dict(sens)
    punto("Prezzi dell'energia: una riduzione del 20% del prezzo di vendita porta il valore attuale netto a "
          f"{eur(s_v['Prezzo di vendita -20%']['VAN'])}. Il rischio può essere ridotto con contratti di vendita a prezzo "
          "fisso per una parte della produzione.")
    if dist:
        punto("Premio sull'energia condivisa: è una componente rilevante dei ricavi; va verificata la durata del "
              "riconoscimento e la permanenza delle condizioni di accesso per tutto l'orizzonte del piano.")
        punto("Consumi delle utenze: l'energia condivisa dipende dai consumi del committente; una loro riduzione abbassa "
              "il premio, mentre l'energia continua a essere venduta.")
    else:
        punto("Consumi del sito: il valore dell'autoconsumo dipende dal profilo dei consumi; una loro riduzione aumenta "
              "l'energia venduta, valorizzata a un prezzo più basso di quella acquistata.")
    punto("Producibilità: il piano usa il meteo storico di diversi anni e il degrado dei moduli; scostamenti annuali sono "
          "normali, la media sul lungo periodo è più stabile.")
    if con_bess:
        punto("Accumulo: la durata dipende dai cicli effettivi; la simulazione stima il degrado e prevede la sostituzione "
              "a fine vita, con un costo in calo nel tempo.")
    punto(f"Costi di investimento: con un investimento superiore del 10% il valore attuale netto è "
          f"{eur(s_v['Investimento +10%']['VAN'])} e il ritorno {_it(s_v['Investimento +10%']['PbP'], 1)} anni.")

    # 10. conclusioni
    titolo("10. Conclusioni")
    par(f"Il {impianto} richiede un investimento di {eur(cap)} e genera nei {n_anni} anni flussi di cassa complessivi per "
        f"{eur(flusso.sum())}, con un valore attuale netto di {eur(base['VAN'])}, un tasso interno di rendimento del "
        f"{_it(base['TIR'], 1, pct=True)} e un ritorno dell'investimento in {_it(base['PbP'], 1)} anni. "
        + ("L'iniziativa resta conveniente in tutti gli scenari di sensibilità esaminati. " if min(s["VAN"] for _, s in sens) > 0
           else "In alcuni scenari di sensibilità il valore attuale netto diventa negativo: le ipotesi relative vanno "
                "verificate con attenzione. ")
        + f"Le emissioni di CO2 equivalente evitate sono pari a {_it(co.evitata_t.sum(), 0)} t.")
    par("I valori derivano dalla simulazione descritta nella relazione tecnico-economica e dalle ipotesi di prezzo e di "
        "costo ivi riportate; non comprendono imposte, agevolazioni fiscali e costi di finanziamento.")
    _scrivi_docx(blocchi, path)
    print(f"   Business plan: {path}")


# #####################################################################################
#  11. PROGRAMMA PRINCIPALE
# #####################################################################################
def bilancio_mensile(sc, r):
    """Bilancio mensile del primo anno di uno scenario [kWh] (mesi nell'ordine del periodo simulato)."""
    Q = sc.q_anno
    gg = np.repeat(sc.giorni[:sc.giorni_anno].to_period("M").astype(str), Q_GIORNO)
    d = pd.DataFrame({"mese": gg, "consumo_kWh": sc.consumi[:Q], "produzione_kWh": r["pv"][:Q],
                      "autoconsumo_diretto_kWh": r["diretto"][:Q], "autoconsumo_bess_kWh": r["scarica"][:Q],
                      "prelievo_kWh": r["prelievo"][:Q], "immissione_kWh": r["immissione"][:Q],
                      "arbitraggio_kWh": r["scarica_arb"][:Q], "carica_rete_arbitraggio_kWh": r["carica_rete"][:Q]})
    d["energia_immessa_totale_kWh"] = (r["diretto"] + r["scarica"] + r["immissione"])[:Q]
    m = d.groupby("mese", sort=False).sum().reset_index()
    ch = pd.Series(r["condivisa_h"][:Q // 4]).groupby(np.asarray(gg[::4])).sum()        # energia condivisa oraria per mese
    m["energia_condivisa_kWh"] = m.mese.map(ch).fillna(0.0).values
    tot = m.drop(columns="mese").sum()
    m = pd.concat([m, pd.DataFrame([{"mese": "TOTALE", **tot.to_dict()}])], ignore_index=True)
    auto = m.autoconsumo_diretto_kWh + m.autoconsumo_bess_kWh
    if str(CONFIGURAZIONE).strip().lower() == "distanza":
        auto = m.energia_condivisa_kWh
        m["prelievo_kWh"] = m.consumo_kWh - auto - m.arbitraggio_kWh             # consumi non coperti
        m["immissione_kWh"] = m.energia_immessa_totale_kWh - auto                 # immessa e non condivisa
    m["autoconsumo %"] = auto / m.produzione_kWh.where(m.produzione_kWh > 0)
    m["autosufficienza %"] = auto / m.consumo_kWh
    return m


def analizza(sc, fv_list, bess_list, titolo, cartella):
    """Griglia FV x BESS, ottimo, matrici e grafici di uno scenario (20 anni o anno cliente)."""
    print(f"\n[6] {titolo.upper()}: {len(fv_list)} taglie FV ({fv_list[0]}-{fv_list[-1]} kWp) x {len(bess_list)} "
          f"capacità BESS ({bess_list[0]}-{bess_list[-1]} kWh) = {len(fv_list) * len(bess_list)} configurazioni "
          f"(BESS in {ACCOPPIAMENTO_BESS}, inverter = {RAPPORTO_AC_DC or 1.0:g} x kWp)")
    extra = [c for ab in CONFRONTI for c in ab] + ([CONFIGURAZIONE_DA_ANALIZZARE] if CONFIGURAZIONE_DA_ANALIZZARE else [])
    if not CON_BESS:
        extra = [(p, 0) for p, _ in extra]
    configurazioni = list(dict.fromkeys([(p, e) for p in fv_list for e in bess_list] + extra))
    risultati, t1 = {}, time.time()
    for i, (p, e) in enumerate(configurazioni, 1):
        risultati[(p, e)] = valuta(simula(sc, p, e))[0]
        if i % max(1, len(configurazioni) // 5) == 0 or i == len(configurazioni):
            print(f"   {i:>4}/{len(configurazioni)} ({time.time() - t1:.0f} s)")
    riepilogo = pd.DataFrame(risultati.values())
    g = riepilogo[riepilogo.FV_kWp.isin(fv_list) & riepilogo.BESS_kWh.isin(bess_list)].reset_index(drop=True)

    ottimo, criteri, frontiera, g = scegli_ottimo(g)
    extra_g = ["FV_kWp", "BESS_kWh", "entro_budget", "ammissibile", "frontiera"] + [c for c in g.columns if c.startswith("punteggio_")]
    riepilogo = riepilogo.merge(g[extra_g], on=["FV_kWp", "BESS_kWh"], how="left")
    print(f"   Configurazioni ottime ({int(g.ammissibile.sum())}/{len(g)} ammissibili con VAN >= {VAN_MINIMO_EUR:,.0f} € "
          f"e payback <= {PBP_MAX_ANNI} anni" + (f" e CAPEX <= {_it(BUDGET_CLIENTE_EUR)} €" if BUDGET_CLIENTE_EUR else "")
          + f"; {int(g.frontiera.sum())} sulla frontiera efficiente)")
    for _, c in criteri.iterrows():
        print(f"   {c.criterio:<16}{c.scelto:<3} FV {c.FV_kWp:>5g} kWp + BESS {c.BESS_kWh:>4g} kWh | CAPEX {c.CAPEX / 1e3:5.0f} k€ | "
              f"autosuff. {c.autosufficienza_pct:5.1%} | VAN {c.VAN / 1e3:5.0f} k€ | PbP {c.PbP:4.1f} | "
              f"imm. non cond. {c.immissione_MWh:6.1f} MWh | {c.come_e_scelta}")

    bordo = [n for n, v, lista in [("FV", ottimo[0], fv_list), ("BESS", ottimo[1], bess_list)]
             if len(lista) > 1 and v in (min(lista), max(lista))]
    if bordo:
        print(f"   ! La configurazione proposta è al limite della griglia ({' e '.join(bordo)}): conviene estendere "
              "l'intervallo in 1.5 per verificare che l'ottimo non sia fuori dalla griglia.")
    dettaglio = CONFIGURAZIONE_DA_ANALIZZARE or ottimo
    if not CON_BESS:
        dettaglio = (dettaglio[0], 0)
    r = simula(sc, *dettaglio)
    kpi, fl = valuta(r)
    print(f"   Dettaglio: FV {dettaglio[0]:g} kWp + BESS {dettaglio[1]:g} kWh | autoconsumo {kpi['autoconsumo_pct']:.1%} | "
          f"autosufficienza {kpi['autosufficienza_pct']:.1%} | VAN {kpi['VAN'] / 1e3:.0f} k€ | PbP {kpi['PbP']:.1f} anni")
    pn, pg, dim_bess = analisi_consumi_notturni(sc, dettaglio[0])
    matrici = matrici_risultati(g)
    grafici(sc, r, kpi, fl, pn, pg, matrici, g, ottimo, criteri, cartella)
    return dict(sc=sc, titolo=titolo, cartella=cartella, risultati=risultati, riepilogo=riepilogo, g=g, ottimo=ottimo,
                criteri=criteri, frontiera=frontiera, matrici=matrici, dettaglio=dettaglio, r=r, kpi=kpi, fl=fl,
                pn=pn, pg=pg, dim_bess=dim_bess)


def salva_serie(sc, r, path):
    Q = sc.q_anno
    pd.DataFrame({
        "datetime": np.repeat(sc.giorni[:sc.giorni_anno].values, Q_GIORNO)
        + np.tile(np.arange(Q_GIORNO) * np.timedelta64(15, "m"), sc.giorni_anno),
        "consumo_kWh": sc.consumi[:Q], "produzione_kWh": r["pv"][:Q], "autoconsumo_diretto_kWh": r["diretto"][:Q],
        "carica_bess_kWh": r["carica"][:Q], "scarica_bess_kWh": r["scarica"][:Q],
        "prelievo_kWh": r["prelievo"][:Q], "immissione_kWh": r["immissione"][:Q],
        "carica_rete_arbitraggio_kWh": r["carica_rete"][:Q], "scarica_arbitraggio_kWh": r["scarica_arb"][:Q],
        "SoC": r["soc"][:Q] if r["soc"] is not None else 0.0,
        "prezzo_acquisto_EUR_kWh": sc.p_acq[:Q], "prezzo_vendita_EUR_kWh": sc.p_ven[:Q],
    }).to_csv(path, sep=";", decimal=",", index=False, date_format="%Y-%m-%d %H:%M")


def main():
    global CON_BESS, ACCOPPIAMENTO_BESS
    if ACCOPPIAMENTO_BESS is None or str(ACCOPPIAMENTO_BESS).strip().lower() in ("none", "nessuno", ""):
        CON_BESS, ACCOPPIAMENTO_BESS = False, "AC"           # nessun accumulo; "AC" serve solo alla valutazione finale
    if ARBITRAGGIO and not CON_BESS:
        print("(ARBITRAGGIO ignorato: nessun accumulo)")
    elif ARBITRAGGIO and str(ACCOPPIAMENTO_BESS).strip().upper() != "AC":
        print("(ARBITRAGGIO ignorato: possibile solo con ACCOPPIAMENTO_BESS = 'AC')")
    elif ARBITRAGGIO:
        print(f"(Arbitraggio attivo: fino al {ARBITRAGGIO_QUOTA_CAPACITA:.0%} della capacità utile caricabile dalla rete, "
              f"margine minimo {SPREAD_MINIMO_EUR_MWH:g} €/MWh)")
    t0 = time.time()
    os.makedirs(CARTELLA_OUTPUT, exist_ok=True)
    if not NUMBA:
        print("(numba non installato: la griglia richiederà qualche minuto)")

    # 1-2. consumi del cliente e bootstrap a 20 anni
    storico = leggi_consumi(FILE_CONSUMI)
    consumi, giorni = bootstrap_consumi(storico)

    # 3. prezzi (per i 20 anni e per i giorni del file del cliente)
    m_ven, m_acq = leggi_prezzi(FILE_PREZZI)
    p_acq, p_ven = prezzi_scenario(m_ven, m_acq, giorni)
    print("   Anno cliente:", end="")
    p_acq_cl, p_ven_cl = prezzi_scenario(m_ven, m_acq, storico.index, 1)

    # 4-5. sito e produzione FV
    lat, lon, sito = trova_sito()
    anni_meteo = produzione_per_kwp(lat, lon)
    pv_kwp = produzione_scenario(anni_meteo)
    pv_cl, anno_meteo_cl = produzione_anno_cliente(anni_meteo, storico.index)

    sc20 = Scenario(consumi, pv_kwp, p_acq, p_ven, giorni, VITA_UTILE, "20 anni")
    sccl = Scenario(storico.values.ravel() * fattori_consumi(1)[0], pv_cl, p_acq_cl, p_ven_cl, storico.index, 1, "anno cliente")

    # 6-9. griglia, ottimo, grafici per le due analisi
    fv_list = griglia(FV_MIN_KWP, FV_MAX_KWP, FV_PASSO_KWP)
    bess_list = griglia(BESS_MIN_KWH, BESS_MAX_KWH, BESS_PASSO_KWH) if CON_BESS else [0]
    A20 = analizza(sc20, fv_list, bess_list, f"Simulazione {VITA_UTILE} anni (bootstrap)",
                   os.path.join(CARTELLA_OUTPUT, "grafici_20anni"))
    ACL = analizza(sccl, fv_list, bess_list,
                   f"Anno cliente {storico.index[0]:%d/%m/%Y}-{storico.index[-1]:%d/%m/%Y} (dati diretti)",
                   os.path.join(CARTELLA_OUTPUT, "grafici_anno_cliente"))
    for X in (A20, ACL):                                     # dati comuni usati dalle due relazioni
        X.update(storico=storico, sito=sito, lat=lat, lon=lon,
                 anni_meteo={a: v.sum() * DT for a, v in anni_meteo.items()}, m_ven=m_ven, m_acq=m_acq)
    ACL["anno_meteo"] = anno_meteo_cl
    # 10. Excel, serie e relazione
    marg_fv, marg_bess = tabelle_marginali(A20["g"])
    confronti = tabella_confronti(A20["risultati"])
    bil = bilancio_mensile(sccl, ACL["r"])
    ACL["bilancio"] = bil
    A20["bilancio"] = bilancio_mensile(sc20, A20["r"])
    xls = os.path.join(CARTELLA_OUTPUT, "risultati_fv_bess.xlsx")
    esporta_excel(xls, A20, ACL, marg_fv, marg_bess, confronti, A20["fl"], A20["kpi"], ACL["dim_bess"], bil)
    salva_serie(sc20, A20["r"], os.path.join(CARTELLA_OUTPUT, "serie_quartoraria_anno1_bootstrap.csv"))
    salva_serie(sccl, ACL["r"], os.path.join(CARTELLA_OUTPUT, "serie_quartoraria_anno_cliente.csv"))
    if not CON_BESS:
        valuta_accumulo(A20, ACL, xls)
    if GENERA_RELAZIONE:
        if GENERA_RELAZIONE_ANNO_CLIENTE:
            scrivi_relazione(ACL, os.path.join(CARTELLA_OUTPUT, "relazione_anno_cliente_FV_BESS.docx"))
        scrivi_relazione(A20, os.path.join(CARTELLA_OUTPUT, "relazione_20anni_FV_BESS.docx"))
    if GENERA_BUSINESS_PLAN:
        scrivi_business_plan(A20, os.path.join(CARTELLA_OUTPUT, "business_plan_FV_BESS.docx"))
    print(f"\nSito: {sito}\nFatto in {time.time() - t0:.0f} s. Risultati in '{CARTELLA_OUTPUT}/'.")
    if MOSTRA_GRAFICI:
        import matplotlib.pyplot as plt
        plt.show()


if __name__ == "__main__":
    main()
