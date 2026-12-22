"""
SIMULATORE FV + BESS - VALUTAZIONE TECNICO-ECONOMICA A PASSO QUARTORARIO SU 20 ANNI  (rev11)
====================================================================================

NOVITÀ DELLA rev11 (logica di dispatch e calcolo economico invariati rispetto alla rev10)
  - SOLO_PRODUCIBILITA: producibilità di ogni sezione (FALDE con "kwp") e dell'impianto, senza consumi e valutazione economica
  - CONFIGURAZIONI_SINGOLE: solo le taglie indicate, senza griglia, matrici e ottimi (anche per l'autoconsumo in sito)
  - moduli in aderenza (MONTAGGIO = 'building'): ingombro dei moduli con GIOCO_MODULI_M, nessun disegno del campo a terra
  - relazione per configurazioni: flussi annui, bolletta e mutuo in una sola tabella; business plan spento

NOVITÀ DELLA rev10 (logica di dispatch e calcolo economico invariati rispetto alla rev9)
  - mutuo (MUTUI): a ogni configurazione si applica il piano con il capitale più vicino all'investimento; rata nella tabella
    del primo anno, paragrafo e grafico dedicati, confronto finale e fogli Excel
  - relazione "per configurazioni" (TIPO_RELAZIONE = 'configurazioni', sezione 12 ter): per configurazioni già scelte
    (1, 2, 3... indicate in RELAZIONE_CONFRONTO), senza ricerca dell'ottimo: un capitolo per configurazione con energia,
    giornata media e giornate tipiche, flussi di cassa del primo anno mese per mese e di tutti gli anni con la media,
    bolletta dell'energia e differenza flusso - bolletta, superficie e piante del campo; poi confronto e conclusioni.
    In questa modalità la griglia FV x BESS è ridotta da sola alle sole taglie delle configurazioni (più veloce)
  - capitolo sull'iperammortamento (IPERAMMORTAMENTO, legge 199/2025 e DI 7/5/2026 art. 8): limite del 105% del
    fabbisogno, sezione agevolata, massimali €/kW e coefficiente α della batteria, risparmio IRES per configurazione
  - Excel: fogli Flussi_mese_<n> e Flussi_anno_<n> (con bolletta, differenza e colonna vuota per la rata del mutuo)
  - consumi: nuova modalità 'nessuna' (consumi misurati, nessun aumento) in MODALITA_CRESCITA_CONSUMI
  - componenti del prezzo di acquisto aggiornate dalle bollette Axpo (dic-25 / ago-26); inflazione 1,8% su prezzi di
    vendita, prezzi di acquisto e costi di esercizio

NOVITÀ DELLA rev8 (logica di dispatch e calcolo economico invariati rispetto alla rev7)
  - relazione a 20 anni con la struttura obiettivo / dati di ingresso / metodi / risultati / conclusioni: tutti gli
    ottimi, poi il confronto tra 2-4 configurazioni (A, B, C, D) e il dettaglio di quelle scelte, indicate con
    RELAZIONE_CONFRONTO e RELAZIONE_DETTAGLIO (sezione 1.5); l'ottimo "prudente" è stato tolto
  - costo dell'accumulo come curva €/kWh sulla capacità, una per il BESS in AC e una per il BESS in DC (sezione 1.8)
  - ogni lancio scrive in una sottocartella nuova di CARTELLA_OUTPUT (data, ora, NOME_SIMULAZIONE): niente sovrascritture
  - Excel: fogli Relazione_configurazioni, Dettaglio_<lettera> e Mensile_<lettera> per le configurazioni di dettaglio

COME SI USA
  1. Compila la sezione 1 - PARAMETRI (file, impianto, BESS, configurazioni, economia).
  2. Metti nella stessa cartella dello script il file consumi del cliente e il file prezzi GME.
  3. Lancia:  python simulatore_fv_bess.py   (i risultati sono in CARTELLA_OUTPUT/AAAAMMGG_HHMMSS_NOME_SIMULAZIONE)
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
  12 RELAZIONE               scrittura Word, grafici semplici, relazione sull'anno cliente (facoltativa)
  12 bis RELAZIONE A 20 ANNI configurazioni A, B, C, D, grafici d'insieme, relazione secondo il modello
  12 ter RELAZIONE PER CONFIGURAZIONI configurazioni 1, 2, 3... già scelte, flussi e bolletta, iperammortamento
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
CARTELLA_OUTPUT = "output"              # cartella dei risultati. Ogni lancio crea una SOTTOCARTELLA NUOVA con data e ora
                                        # (es. output/20261117_153012_Cortona): i risultati dei lanci precedenti non vengono
                                        # mai sovrascritti. La cache PVGIS resta in CARTELLA_OUTPUT, condivisa tra i lanci
NOME_SIMULAZIONE = ""                   # etichetta aggiunta al nome della sottocartella (es. "Cortona_griglia_completa");
                                        # vuoto = nessuna etichetta
SOTTOCARTELLA_PER_LANCIO = True         # True = una sottocartella per ogni lancio (consigliato); False = scrive direttamente
                                        # in CARTELLA_OUTPUT (la usa l'app web, che ha già una cartella diversa per ogni lancio)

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
]                                       # solo producibilità: al posto di quota si indica la potenza, es. kwp=120
SOLO_PRODUCIBILITA = False              # True = calcola solo la producibilità di ogni sezione (FALDE con "kwp") e dell'impianto
                                        # intero: niente consumi, prezzi, accumulo e valutazione economica
PERDITE_SISTEMA_PCT = 14.0              # perdite PVGIS (cavi, inverter, sporcamento, mismatch) [%]
MONTAGGIO = "free"                      # 'free' (a terra / pensilina) | 'building' (in aderenza alla copertura)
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
FV_MIN_KWP, FV_MAX_KWP, FV_PASSO_KWP = 100,500,50        # griglia delle taglie FV
BESS_MIN_KWH, BESS_MAX_KWH, BESS_PASSO_KWH = 200,800,50   # griglia delle capacità BESS
CONFIGURAZIONE_DA_ANALIZZARE = (500, 450)    # (kWp, kWh) mostrata nei grafici di dettaglio, es. (275, 200);
                                        # None = configurazione ottima tecnico-economica
CONFIGURAZIONI_SINGOLE = []             # solo queste (kWp, kWh), senza griglia né matrici, es. [(500, 800), (350, 800)];
                                        # [] = griglia 1.5. Con TIPO_RELAZIONE = 'configurazioni' valgono quelle di RELAZIONE_CONFRONTO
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
OTTIMI_PERSONALIZZATI = {}              # altri ottimi combinati: {"nome": {indicatore: peso}}, es. {"mio": {"van": 2, "autosufficienza": 1}}
BUDGET_CLIENTE_EUR = None               # investimento massimo disponibile [€]; le configurazioni con CAPEX superiore sono
                                        # escluse. Se nessuna rientra viene segnalato e indicata la più vicina. None = nessun limite
CRITERIO_OTTIMO = "assoluto"            # configurazione proposta: 'assoluto' | 'finanziario' | 'energetico' |
                                        # 'autosufficienza' | 'van' | 'pbp' | 'capex' | 'min_immessa' | 'ginocchio' | 'target'
                                        # (oppure il nome di un ottimo in OTTIMI_PERSONALIZZATI)
AUTOSUFFICIENZA_TARGET = 0.75           # criterio 'target': quota dei consumi da coprire
COSTO_MAX_PUNTO_EUR = 60000              # criterio 'costo_marginale': € di CAPEX accettati per +1 punto %
                                        # (dalla rev7 il criterio 'costo_marginale' è stato tolto: valore non più usato)
PBP_MAX_ANNI = 6                       # vincolo per tutti i criteri: escluse le configurazioni con payback semplice > 12 anni
VAN_MINIMO_EUR = 0                      # vincolo per tutti i criteri: escluse le configurazioni con VAN < 0 €

# Configurazioni presentate nella relazione a 20 anni (vedi sezione 12)
# La relazione presenta prima TUTTI gli ottimi (tabella), poi confronta da 2 a 4 configurazioni, indicate con le
# lettere A, B, C, D nell'ordine dell'elenco, e ne analizza alcune nel dettaglio (prestazioni, bilancio mensile,
# giornate tipo, flussi di cassa anno per anno, premio sociale, CO2). Ogni voce dell'elenco può essere:
#   - il nome di un ottimo: 'assoluto' | 'finanziario' | 'energetico' | 'autosufficienza' | 'van' | 'pbp' | 'capex' |
#     'min_immessa' | 'ginocchio' | 'target' (o un ottimo in OTTIMI_PERSONALIZZATI), calcolato con i vincoli sopra
#   - 'autosufficienza_griglia': la massima autosufficienza di tutta la griglia SENZA il limite sul payback
#     (restano budget e VAN minimo): mostra fin dove si arriva spendendo di più
#   - una configurazione precisa (kWp, kWh), es. (400, 800): viene simulata anche se è fuori dalla griglia
# Se due voci portano alla stessa configurazione, compare una volta sola (con entrambi i ruoli).
RELAZIONE_CONFRONTO = ["pbp", "van", "target", "autosufficienza_griglia"]   # 2-4 voci -> A, B, C, D
RELAZIONE_DETTAGLIO = ["van", "autosufficienza_griglia"]   # configurazioni analizzate nel dettaglio: stesse voci di sopra
                                        # oppure le lettere ("A", "B", ...) dell'elenco RELAZIONE_CONFRONTO; una voce che non
                                        # è tra quelle a confronto viene aggiunta al confronto
AUTOSUFFICIENZA_DESIDERATA = 0.80       # quota dei consumi che il cliente vorrebbe coprire, solo per la relazione (domanda
                                        # nell'obiettivo e linea nei grafici); None = si usa solo AUTOSUFFICIENZA_TARGET
MOTIVO_AUMENTO_CONSUMI = ("che tiene conto dell'ampliamento dell'attività del committente: si assume che, con le nuove "
                          "lavorazioni e le nuove utenze previste, i consumi del primo anno di esercizio siano superiori "
                          "a quelli misurati")   # frase della relazione sul perché dell'aumento dei consumi
                                        # ('costante'); vuoto = nessuna motivazione

# Tipo di relazione (sezione 12 ter)
TIPO_RELAZIONE = "ottimi"               # 'ottimi': relazione a 20 anni con tutti gli ottimi e 2-4 configurazioni A, B, C, D
                                        # 'configurazioni': configurazioni già scelte, nell'ordine di RELAZIONE_CONFRONTO
                                        #   (es. [(500, 800), (350, 800), (500, 450)]), numerate 1, 2, 3 e tutte nel dettaglio;
                                        #   niente ricerca dell'ottimo, flussi di cassa mese per mese e anno per anno, bolletta.
                                        #   Solo per l'autoconsumo a distanza (CONFIGURAZIONE = 'distanza')
TESTO_SCELTA_CONFIGURAZIONI = ""        # 'configurazioni': frase che introduce l'elenco, es. "Sono analizzate tre configurazioni,
                                        #   emerse dall'incontro con il cliente"; vuoto = frase standard
NOTE_OBIETTIVO = []                     # 'configurazioni': altri paragrafi dell'obiettivo (elenco di frasi)
MUTUI = []                              # 'configurazioni': piani di mutuo proposti, (capitale €, rata mensile €, numero di rate),
                                        #   es. [(600000, 6363.93, 120), (700000, 7424.59, 120)]; a ogni configurazione si
                                        #   applica quello con il capitale più vicino all'investimento. [] = nessun mutuo.
                                        #   La prima rata è nel primo mese di esercizio. VAN e payback non cambiano
MUTUO_DESCRIZIONE = ""                  # condizioni del mutuo da riportare in relazione (una o più frasi); vuoto = nessuna
IPERAMMORTAMENTO = True                 # 'configurazioni': capitolo sull'iperammortamento (L. 199/2025, DI 7/5/2026 art. 8)
IPER_SEZIONE_KWP = None                 # kWp della sezione agevolata se l'intero campo supera il 105% del fabbisogno;
                                        #   None = multiplo di 50 kWp più grande entro il limite
IPER_LETTERA_MODULI = "c"               # moduli ENEA considerati: 'b' (celle UE >= 23,5%) o 'c' (bifacciali HJT/tandem UE >= 24%)
IPER_NOTA_MODULI = ("Poiché oggi non sono disponibili moduli di lettera b), nel seguito si considerano solo moduli di "
                    "lettera c).")      # frase sui moduli nei requisiti; vuoto = nessuna
IPER_ALIQUOTA_IRES = 0.24               # aliquota per il risparmio d'imposta

# ---- 1.6 Consumi e bootstrap ---------------------------------------------------------
ANNO_INIZIO = 2027                      # primo anno di esercizio
VITA_UTILE = 20                         # anni simulati e orizzonte del VAN
MODALITA_CRESCITA_CONSUMI = "nessuna"   # come variano i consumi del file del cliente (vale per 20 anni e per l'anno cliente).
                                        # Si usa UN SOLO parametro, quello della modalità scelta:
                                        # 'nessuna' : consumi misurati, nessun aumento (gli altri parametri sono ignorati)
                                        # 'costante': tutti gli anni = consumi forniti x (1 + AUMENTO_CONSUMI)
                                        # 'lineare' : anno k = consumi forniti x (1 + k x CRESCITA_CONSUMI)
                                        # 'scalini' : aumenti a gradini definiti in SCALINI_CONSUMI
AUMENTO_CONSUMI = 0.0                   # solo 'costante': aumento fisso sui consumi forniti, es. 0.10 = +10% tutti gli anni
CRESCITA_CONSUMI = 0.01                 # solo 'lineare': crescita annua, es. 0.01 -> anno k = storico x (1 + k x 1%)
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
COMPONENTI_ACQUISTO = {               # valori medi delle bollette Axpo (BTA6, dic-25 e ago-26); escluse quota fissa,
                                        # quota potenza e IVA
    "perdite_rete":            0.10,     # frazione - coefficiente perdite 1,10 (BT)
    "spread_fornitore":        0.01537,  # €/kWh - spread 0,0117 x 1,10 + commercializzazione 0,0025
    "dispacciamento":          0.01015,  # €/kWh - corrispettivi Terna in bolletta, media dic-25 / ago-26
    "capacita":                0.01197,  # €/kWh - media dic-25 / ago-26, perdite incluse
    "trasporto_quota_energia": 0.01481,  # €/kWh - quota energia della spesa di rete, media dic-25 / ago-26
    "oneri_ASOS_ARIM":         0.03863,  # €/kWh - quota energia ASOS + ARIM, media dic-25 / ago-26
    "accisa":                  0.0125,   # €/kWh - D.Lgs 504/95, primi 200 MWh/mese
}
COSTI_VENDITA_EUR_KWH = 0.0             # €/kWh tolti a ogni kWh venduto (corrispettivi GSE / trader); 0 = pagato al prezzo zonale
PREZZO_MEDIO_ANNO1_EUR_MWH = None       # il file GME dà l'andamento di un anno storico (2025, CNOR medio 116,8 €/MWh).
                                        # Se si indica un valore (es. 100 da forward) tutti i prezzi del file vengono riscalati
                                        # per avere quella media nel primo anno, mantenendo la forma oraria e stagionale.
                                        # None = prezzi del file così come sono
VARIAZIONE_PREZZO_ACQUISTO = 0.018      # variazione annua composta del prezzo di acquisto (intero, componenti comprese)
                                        # dal 2° anno: anno k = prezzo anno 1 x (1 + 1,8%)^(k-1); 0 = prezzi costanti per 20 anni
VARIAZIONE_PREZZO_VENDITA = 0.018       # come sopra, per il prezzo di vendita (il premio sull'energia condivisa resta fisso)
CONFIGURAZIONE = "distanza"             # 'distanza': autoconsumo a distanza - tutta l'energia prodotta è venduta in rete e
                                        #   sull'energia condivisa (minimo orario tra immessa e consumata) si riceve il premio
                                        #   INCENTIVO_AUTOCONSUMO_EUR_KWH; nessuna riduzione della spesa per l'energia acquistata
                                        # 'sito': impianto nel sito del cliente (minore acquisto di energia + vendita eccedenze)
QUOTA_PREMIO_PRODUTTORE = 0.55          # 'distanza': il premio sull'energia condivisa fino al 55% dell'energia immessa resta al
                                        #   produttore; quello sull'eccedenza va a finalità sociali (escluso da VAN e payback)
CONTRIBUTO_ARERA_EUR_KWH = 0.0          # 'distanza': eventuale restituzione di componenti tariffarie sull'energia condivisa

# ---- 1.8 Economia --------------------------------------------------------------------
CAPEX_FV_CURVA = [(100, 1370),(200, 1320), (300, 1120),(350, 1070),(400, 1020), (500, 970),(600, 930), (700,870), (1000, 790)]   # (kWp, €/kWp) chiavi in mano, interpolata
CAPEX_FV_FISSO = 0                  # € progettazione, pratiche, connessione
# Costo dell'accumulo come quello del FV: curva (capacità nominale kWh, €/kWh) interpolata sulla capacità; prima del
# primo punto e dopo l'ultimo vale il valore del punto estremo. Si usa la curva dell'accoppiamento scelto (ACCOPPIAMENTO_BESS).
CAPEX_BESS_CURVA_AC = [(100, 235), (200, 235), (400, 235), (600, 235), (800, 235), (1000, 235)]   # (kWh, €/kWh) BESS in AC
CAPEX_BESS_CURVA_DC = [(100, None), (200, None), (400, None), (600, None), (800, None), (1000, None)]  # (kWh, €/kWh) BESS in
                                        # DC: DA COMPILARE (con valori None il programma si ferma se ACCOPPIAMENTO_BESS = 'DC')
CAPEX_BESS_FISSO = 20000                 # € opere, quadri, pratiche antincendio
OPEX_FV_EUR_KWP_ANNO = 12
OPEX_BESS_PCT_CAPEX = 0.015
OPEX_FISSO_EUR_ANNO = 0                 # > 0: costo di esercizio fisso [€/anno, IVA esclusa] al posto di FV €/kWp + % BESS
                                        #   (es. 5000), uguale per tutte le configurazioni; 0 = calcolo per kWp e per BESS
ASSICURAZIONE_PCT_CAPEX = 0
INFLAZIONE_OPEX = 0.018                 # variazione annua dei costi di esercizio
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
GENERA_BUSINESS_PLAN = False            # True = scrive anche il business plan (output/business_plan_FV_BESS.docx) sulla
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
GIOCO_MODULI_M = 0.025                  # moduli in aderenza: spazio tra un modulo e quelli vicini, su tutti i lati [m] (di solito 2-3 cm)
# Strutture (pensiline) a terra: il passo tra le file si calcola da solo (DISTANZA_FILE_M = None)
DISPOSIZIONE_MODULI = "verticale"       # 'verticale': lato lungo del modulo in pendenza | 'orizzontale': lato corto in pendenza
MODULI_PER_STRUTTURA = 15               # moduli affiancati lungo ogni struttura (struttura = MODULI_IN_ALTEZZA x 12 moduli)
DISTANZA_STRUTTURE_M = 2              # spazio tra due strutture affiancate nella stessa fila [m]
STRUTTURE_PER_FILA = None               # strutture in ogni fila; None = scelte per un campo RAPPORTO_CAMPO volte più largo che profondo
RAPPORTO_CAMPO = 1.5                    # larghezza (est-ovest) / profondità (nord-sud) del campo se STRUTTURE_PER_FILA = None
ALTEZZA_BORDO_INFERIORE_M = 0.8         # altezza da terra del bordo basso dei moduli (solo per il disegno della sezione)
FATTORE_EMISSIONE_KGCO2_KWH = 0.1926    # kg CO2/kWh consumato - ISPRA, Rapporto 430/2026, consumi elettrici 2024

NOMI_PARAMETRI = [k for k in dict(globals()) if k.isupper() and k not in ("NUMBA",)]
CARTELLA_LANCIO = None                  # uso interno: cartella dei risultati di questo lancio (impostata da main)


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
    if m in ("nessuna", "nessuno", "zero", "none", ""):
        return np.ones(n)
    if m == "costante":
        return np.full(n, 1 + AUMENTO_CONSUMI)
    if m == "lineare":
        return 1 + CRESCITA_CONSUMI * np.arange(1, n + 1)
    if m == "scalini":
        f = np.ones(n)
        for anno, aumento in SCALINI_CONSUMI:
            f[max(int(anno), 1) - 1:] += aumento
        return f
    sys.exit(f"MODALITA_CRESCITA_CONSUMI = '{MODALITA_CRESCITA_CONSUMI}' non valida: usare 'nessuna', 'costante', 'lineare' o 'scalini'.")


def descrizione_crescita():
    """Frase che descrive come sono stati aumentati i consumi (per stampa e relazione)."""
    m = str(MODALITA_CRESCITA_CONSUMI).strip().lower()
    if m in ("nessuna", "nessuno", "zero", "none", ""):
        return "consumi del cliente come misurati, senza aumenti"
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
        f = os.path.join(CARTELLA_LANCIO or CARTELLA_OUTPUT, "consumi_bootstrap_20anni.csv")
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
    n = lambda v: v if v is None else f"{float(v):g}"         # 30 e 30.0 sono la stessa esposizione
    return f"{lat:.4f}|{lon:.4f}|{n(f['inclinazione'])}|{n(f['azimut'])}|{float(PERDITE_SISTEMA_PCT)}|{MONTAGGIO}"


def _in_cache(cache, k):
    """Chiave presente in cache: quella attuale oppure quella delle versioni precedenti (30.0|0.0); altrimenti k."""
    if k in cache:
        return k
    a = k.split("|")
    vecchia = "|".join(a[:2] + [x if x == "None" else str(float(x)) for x in a[2:4]] + a[4:])
    return vecchia if vecchia in cache else k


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


def produzione_per_kwp(lat, lon, per_falda=None):
    """Somma delle falde pesata sulle quote -> {anno meteo: array 365 x 96 [kW per kWp]}. Se per_falda è una lista, vi si
    aggiunge (falda, {anno meteo: array}) per ogni falda."""
    print("\n[5] FOTOVOLTAICO - PVGIS")
    os.makedirs(CARTELLA_OUTPUT, exist_ok=True)
    cache_file = os.path.join(CARTELLA_OUTPUT, "pvgis_cache.json")     # cache condivisa da tutti i lanci
    cache = json.load(open(cache_file)) if os.path.exists(cache_file) else {}
    tot_quote = sum(f["quota"] for f in FALDE)
    anni = None
    for f in FALDE:
        k = _in_cache(cache, _chiave_cache(lat, lon, f))
        if k not in cache:
            try:
                cache[k] = dict(zip(["time", "P"], _scarica_pvgis(lat, lon, f)))
            except Exception as e:
                sys.exit(f"   PVGIS non raggiungibile ({e}). Serve una connessione internet.")
            json.dump(cache, open(cache_file, "w"))
        a = pvgis_a_quartorario(cache[k]["time"], cache[k]["P"])
        if per_falda is not None:
            per_falda.append((f, a))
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
#          costo BESS = CAPEX_BESS_FISSO + kWh x €/kWh letto sulla curva dell'accoppiamento (CAPEX_BESS_CURVA_AC o
#                       CAPEX_BESS_CURVA_DC, interpolata sulla capacità)                  (0 se BESS = 0)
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
def curva_capex_bess():
    """Curva (kWh, €/kWh) del costo dell'accumulo per l'accoppiamento scelto (DC solo se ACCOPPIAMENTO_BESS = 'DC')."""
    dc = str(ACCOPPIAMENTO_BESS).strip().upper() == "DC"
    return ("CAPEX_BESS_CURVA_DC", CAPEX_BESS_CURVA_DC) if dc else ("CAPEX_BESS_CURVA_AC", CAPEX_BESS_CURVA_AC)


def controlla_curva_capex_bess():
    """Ferma il programma se la curva del costo dell'accumulo da usare non è compilata o non è valida."""
    nome, curva = curva_capex_bess()
    if not curva or any(len(c) != 2 or c[0] is None or c[1] is None for c in curva):
        sys.exit(f"   STOP: {nome} non è compilata (servono coppie (kWh, €/kWh) senza valori None). Compilare la curva "
                 "nella sezione 1.8 e rilanciare" + ("" if CON_BESS else " (senza accumulo serve alla valutazione finale "
                                                    "sull'accumulo; in alternativa usare ACCOPPIAMENTO_BESS = 'AC')") + ".")
    kwh = [float(c[0]) for c in curva]
    if any(b <= a for a, b in zip(kwh, kwh[1:])) or any(float(c[1]) < 0 for c in curva):
        sys.exit(f"   STOP: {nome} non valida: le capacità (kWh) devono essere crescenti e i costi (€/kWh) non negativi.")


def eur_kwh_bess(kwh):
    """Costo specifico dell'accumulo [€/kWh] letto sulla curva dell'accoppiamento, interpolato sulla capacità."""
    curva = curva_capex_bess()[1]
    return float(np.interp(kwh, [float(c[0]) for c in curva], [float(c[1]) for c in curva]))


def capex(kwp, kwh):
    eur_kwp = float(np.interp(kwp, [c[0] for c in CAPEX_FV_CURVA], [c[1] for c in CAPEX_FV_CURVA]))
    c_fv = CAPEX_FV_FISSO + kwp * eur_kwp if kwp > 0 else 0.0
    c_bess = CAPEX_BESS_FISSO + kwh * eur_kwh_bess(kwh) if kwh > 0 else 0.0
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
    base = OPEX_FISSO_EUR_ANNO if OPEX_FISSO_EUR_ANNO else kwp * OPEX_FV_EUR_KWP_ANNO + c_bess * OPEX_BESS_PCT_CAPEX
    a["opex_EUR"] = -(base + cap * ASSICURAZIONE_PCT_CAPEX) * (1 + INFLAZIONE_OPEX) ** (y - 1)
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
         "energetico": PESI_OTTIMO_ENERGETICO}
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


CRITERI_SINGOLI = ["autosufficienza", "van", "pbp", "capex", "min_immessa", "ginocchio", "target"]
LETTERE = "ABCDEFGH"


def _voce_relazione(v):
    """Voce di RELAZIONE_CONFRONTO / RELAZIONE_DETTAGLIO normalizzata: (kWp, kWh) come tupla, una lettera ('A', 'B'...)
    oppure il nome di un ottimo; None se non riconoscibile. (Dall'app web le coppie arrivano come liste.)"""
    if isinstance(v, str):
        t = v.strip()
        return t.upper() if len(t) == 1 and t.upper() in LETTERE else t
    if isinstance(v, (list, tuple)) and len(v) == 2:
        try:
            return (float(v[0]), float(v[1]))
        except (TypeError, ValueError):
            return None
    return None


def controlla_voci_relazione():
    """Ferma il programma PRIMA delle simulazioni se una voce di RELAZIONE_CONFRONTO / RELAZIONE_DETTAGLIO non è valida."""
    if not GENERA_RELAZIONE:
        return
    if str(TIPO_RELAZIONE).strip().lower() not in ("ottimi", "configurazioni"):
        sys.exit(f"   STOP: TIPO_RELAZIONE = {TIPO_RELAZIONE!r} non valido: usare 'ottimi' o 'configurazioni'.")
    if str(IPER_LETTERA_MODULI).strip().lower() not in ("b", "c"):
        sys.exit(f"   STOP: IPER_LETTERA_MODULI = {IPER_LETTERA_MODULI!r} non valido: usare 'b' o 'c'.")
    per_conf = str(TIPO_RELAZIONE).strip().lower() == "configurazioni"
    if per_conf and str(CONFIGURAZIONE).strip().lower() != "distanza":
        print("   ! TIPO_RELAZIONE = 'configurazioni' è pensata per l'autoconsumo a distanza: con 'sito' si scrive la "
              "relazione a 20 anni con gli ottimi.")
        per_conf = False
    ammessi = set(ottimi_combinati()) | set(CRITERI_SINGOLI) | {"autosufficienza_griglia"}
    conf, det = list(RELAZIONE_CONFRONTO or []), [] if per_conf else list(RELAZIONE_DETTAGLIO or [])
    if not conf:
        sys.exit("   STOP: RELAZIONE_CONFRONTO è vuoto: indicare da 2 a 4 configurazioni da confrontare in relazione.")
    for nome, elenco, lettere_ok in (("RELAZIONE_CONFRONTO", conf, False), ("RELAZIONE_DETTAGLIO", det, True)):
        for v in elenco:
            x = _voce_relazione(v)
            ok = (isinstance(x, tuple) and x[0] > 0 and x[1] >= 0) or \
                 (isinstance(x, str) and (x in ammessi or (lettere_ok and len(x) == 1 and LETTERE.index(x) < len(conf))))
            if not ok:
                sys.exit(f"   STOP: voce {v!r} di {nome} non riconosciuta. Ammessi: (kWp, kWh), "
                         + ("una lettera da A a " + LETTERE[len(conf) - 1] + ", " if lettere_ok else "")
                         + ", ".join(sorted(ammessi)))
    if len(conf) > 4 and not per_conf:
        print(f"   ! RELAZIONE_CONFRONTO ha {len(conf)} voci: la relazione è pensata per 2-4 configurazioni a confronto.")


def scegli_ottimo(g, con_vincoli=True):
    g = g.copy()
    note = []                                            # avvisi sui vincoli (riportati anche in relazione)
    # 1. vincolo di budget (rigido)
    g["entro_budget"] = True
    budget_superato = False
    if BUDGET_CLIENTE_EUR and con_vincoli:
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
    g["ammissibile"] = True if not con_vincoli else g.entro_budget & (g.VAN >= VAN_MINIMO_EUR) & (g.PbP <= PBP_MAX_ANNI)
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
    ordine = (["assoluto", "finanziario", "energetico"]
              + [c for c in combinati if c not in ("assoluto", "finanziario", "energetico")]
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
def grafico_giornata_media(sc, r, file, titolo, chiudi=True):
    """Giornata media di ogni mese del primo anno: consumi coperti da FV diretto, scarica BESS e rete (01).
    Usato nei grafici dell'analisi e nella relazione per ogni configurazione analizzata nel dettaglio."""
    import matplotlib.pyplot as plt
    mesi = ["Gen", "Feb", "Mar", "Apr", "Mag", "Giu", "Lug", "Ago", "Set", "Ott", "Nov", "Dic"]
    S, G = sc.q_anno, sc.giorni_anno
    mese_q = np.repeat(np.asarray(sc.giorni[:G].month), Q_GIORNO)
    ore = np.arange(Q_GIORNO) / 4
    with plt.rc_context({"figure.dpi": 110, "axes.grid": True, "grid.alpha": .3, "font.size": 9}):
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
        fig.suptitle(titolo)
        fig.tight_layout(rect=(0, 0.04, 1, 0.97))
        fig.savefig(file, dpi=130)
        if chiudi:
            plt.close(fig)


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
    grafico_giornata_media(sc, r, os.path.join(out, "01_giornata_media_mensile.png"), f"Giornata media di ogni mese - {periodo} - {tag}", chiudi=not MOSTRA_GRAFICI)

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
    if matrici:                                          # configurazioni singole: nessuna matrice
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
def esporta_excel(path, A20, ACL, marg_fv, marg_bess, confronti, fl20, kpi20, dim_bess, bil_mensile, rel=None):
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

    griglia_ = bool(A20["matrici"])                      # False = configurazioni singole: niente ottimi, frontiera e matrici
    # ---- ottimo e frontiera (due blocchi)
    fmt_crit = dict(CAPEX=eur, VAN=eur, PbP="0.0", autosufficienza_pct=pct, autoconsumo_pct=pct, costo_punto_autosuff=eur,
                    immissione_MWh="#,##0.0", punteggio="0.00")
    if griglia_:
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
    for nome, col, descr, fmt, verso in INDICATORI_MATRICI if griglia_ else []:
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
    if len(marg_fv) and griglia_:
        tabella("Marginale_FV", marg_fv, f"Aumento della taglia FV a parità di BESS - {A20['titolo']}",
                "Ogni riga confronta una taglia con quella precedente. ΔVAN > 0: i kWp in più si ripagano.",
                {c: eur for c in marg_fv.columns if "€" in c})
    if len(marg_bess) and griglia_:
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
    if rel:                                              # configurazioni A, B, C... della relazione
        voci = ["FV_kWp", "BESS_kWh", "CAPEX", "CAPEX_FV", "CAPEX_BESS", "produzione_MWh", "energia_condivisa_MWh",
                "autocons_totale_MWh", "autoconsumo_pct", "autosufficienza_pct", "prelievo_MWh", "immissione_MWh",
                "cicli_eq_anno", "SoH_finale", "ricavi_anno1", "incentivo_anno1", "beneficio_anno1", "PbP", "PbP_attualizzato",
                "VAN", "premio_sociale_totale_EUR"]
        rc = pd.DataFrame([dict(lettera=c["lettera"], ruoli=", ".join(c["ruoli"]), dettaglio="sì" if c["dettaglio"] else "",
                                **{v: c["k"].get(v) for v in voci}) for c in rel["conf"]])
        tabella("Relazione_configurazioni", rc, f"Configurazioni a confronto nella relazione - {A20['titolo']}",
                "Lettere come in relazione (RELAZIONE_CONFRONTO); ruoli = obiettivi per cui la configurazione è scelta "
                "('manuale' = indicata come (kWp, kWh)); dettaglio = analizzata nel dettaglio (RELAZIONE_DETTAGLIO).",
                {**{c: pct for c in rc.columns if c.endswith("pct") or c == "SoH_finale"},
                 **{c: eur for c in rc.columns if c.startswith(("CAPEX", "VAN", "ricavi", "incentivo", "beneficio", "premio"))}})
        for c in rel["det"]:
            nome_c = f"{c['kwp']:g}+{c['kwh']:g}"
            tabella(f"Dettaglio_{c['lettera']}_{nome_c}", c["fl"],
                    f"{A20['titolo']}: configurazione {c['lettera']}, FV {c['kwp']:g} kWp + BESS {c['kwh']:g} kWh",
                    "Flussi energetici (kWh) ed economici (€) anno per anno.",
                    {**{x: eur for x in c["fl"].columns if x.endswith(("_kWh", "_EUR"))},
                     "autoconsumo_pct": pct, "autosufficienza_pct": pct, "SoH_fine_anno": pct})
            tabella(f"Mensile_{c['lettera']}_{nome_c}", c["bil"],
                    f"Bilancio mensile del primo anno simulato: configurazione {c['lettera']}, {nome_c}", "Energie in kWh.",
                    {**{x: eur for x in c["bil"].columns if x.endswith("kWh")},
                     **{x: pct for x in c["bil"].columns if x.endswith("%")}})
            if "mensile" in c:                           # relazione per configurazioni: flussi e bolletta
                fm = c["mensile"].copy()
                mu = mutuo_per(c["k"]["CAPEX"], len(c["fl"]))
                fm["rata_mutuo_EUR"] = -mu["rate"][0] / 12 if mu else None
                if mu:
                    fm["saldo_EUR"] = fm.differenza_EUR + fm.rata_mutuo_EUR
                tabella(f"Flussi_mese_{c['lettera']}_{nome_c}", fm,
                        f"Flussi di cassa e bolletta del primo anno, mese per mese: configurazione {c['lettera']}, {nome_c}",
                        "Premio ripartito sui mesi in proporzione all'energia condivisa, costi di esercizio in parti uguali. "
                        "Bolletta = consumi x prezzo di acquisto; differenza = flusso dell'impianto - bolletta. "
                        + ("Saldo = differenza + rata del mutuo (negativa)." if mu else "Colonna rata_mutuo_EUR da compilare."),
                        {x: eur for x in fm.columns if x.endswith(("_kWh", "_EUR"))})
                fa = bolletta_e_differenza(c["fl"])[["anno", "consumo_kWh", "produzione_kWh", "energia_condivisa_kWh",
                                                     "ricavi_immissione_EUR", "arbitraggio_EUR",
                                                     "incentivo_autoconsumo_EUR", "costi_EUR", "flusso_EUR",
                                                     "bolletta_EUR", "differenza_EUR", "cumulato_EUR"]].copy()
                media = fa.drop(columns=["anno", "cumulato_EUR"]).mean()
                fa = pd.concat([fa.astype(object), pd.DataFrame([{"anno": "Media", **media.to_dict()}])],
                               ignore_index=True)
                fa["rata_mutuo_EUR"] = list(-mu["rate"]) + [-mu["rate"].mean()] if mu else None
                if mu:
                    fa["saldo_EUR"] = fa.differenza_EUR + fa.rata_mutuo_EUR
                tabella(f"Flussi_anno_{c['lettera']}_{nome_c}", fa,
                        f"Flussi di cassa e bolletta anno per anno: configurazione {c['lettera']}, {nome_c}",
                        "Cumulato = somma dei flussi meno l'investimento. "
                        + ("Saldo = differenza + rata del mutuo (negativa)." if mu else "Colonna rata_mutuo_EUR da compilare."),
                        {x: eur for x in fa.columns if x.endswith(("_kWh", "_EUR"))})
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
         "autosufficienza": f"Massima {cop}", "van": "Massimo VAN",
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


def quote_energia(fls, bil, vent):
    """Quote per gli anelli 'origine dei consumi' e 'destinazione dell'energia prodotta' (grafico R2 e testo della
    relazione): sui totali degli anni simulati (vent = True) o sul bilancio dell'anno cliente. Frazioni dei consumi e
    della produzione, con etichette e colori."""
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    GIALLO, VERDE, GRIGIO, AZZURRO, ARB = "#f2c230", "#2e8b57", "#9aa5b1", "#7fb3ff", "#a569bd"
    if vent:
        tot = fls.sum(numeric_only=True)
        arb_tot = fls.scarica_arbitraggio_kWh.sum()
    else:
        tot = bil[bil.mese == "TOTALE"].iloc[0]
        arb_tot = tot.arbitraggio_kWh
    if dist:
        td = fls.sum(numeric_only=True)
        cons, prod = td.consumo_kWh, td.produzione_kWh
        v1 = [td.energia_condivisa_kWh, arb_tot, max(cons - td.energia_condivisa_kWh - arb_tot, 0)]
        e1 = ["Coperti con energia condivisa", "Coperti dall'accumulo con energia acquistata (arbitraggio)",
              "Non coperti dall'impianto (presi dalla rete)"]
        c1 = [GIALLO, ARB, GRIGIO]
        v2 = [td.condivisa_premio_produttore_kWh, td.condivisa_premio_sociale_kWh,
              max(td.energia_immessa_totale_kWh - td.energia_condivisa_kWh, 0), max(prod - td.energia_immessa_totale_kWh, 0)]
        e2 = ["Condivisa - premio al produttore", "Condivisa - premio per finalità sociali",
              "Immessa, non condivisa (prezzo di mercato)", "Perdite (batteria e conversioni)"]
        c2 = [GIALLO, "#e8832a", AZZURRO, "#d5d8dc"]
        t1, t2 = "Consumi coperti con energia condivisa", "Dove va l'energia prodotta (tutta immessa in rete)"
    else:
        cons, prod = tot.consumo_kWh, tot.produzione_kWh
        v1 = [tot.autoconsumo_diretto_kWh, tot.autoconsumo_bess_kWh, arb_tot, tot.prelievo_kWh]
        e1 = ["Coperto subito dal fotovoltaico", "Coperto dalla batteria", "Coperto dalla batteria con energia acquistata "
              "(arbitraggio)", "Preso dalla rete"]
        c1 = [GIALLO, VERDE, ARB, GRIGIO]
        perdite = max(prod - tot.autoconsumo_diretto_kWh - tot.autoconsumo_bess_kWh - tot.immissione_kWh, 0)
        v2 = [tot.autoconsumo_diretto_kWh, tot.autoconsumo_bess_kWh, tot.immissione_kWh, perdite]
        e2 = ["Consumata subito", "Consumata in seguito, tramite la batteria", "Venduta alla rete",
              "Perdite (batteria e conversioni)"]
        c2 = [GIALLO, VERDE, AZZURRO, "#d5d8dc"]
        t1, t2 = "Da dove arriva l'energia consumata", "Dove va l'energia prodotta dal fotovoltaico"
    return dict(cons=cons, prod=prod, consumi=[v / cons for v in v1], e_consumi=e1, c_consumi=c1, t_consumi=t1,
                prodotta=[v / prod if prod > 0 else 0.0 for v in v2], e_prodotta=e2, c_prodotta=c2, t_prodotta=t2)


def grafici_relazione(A, cartella=None, solo=None):
    """Grafici SEMPLICI per la relazione (configurazione A["dettaglio"]): nomi in italiano corrente, colori fissi,
    niente sigle tecniche. Salvati in <cartella dell'analisi>/per_relazione/ (o in 'cartella'); solo = chiavi da
    produrre (es. {"R1", "R2"}), None = tutti. Ritorna {chiave: percorso}."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    cartella = cartella or os.path.join(A["cartella"], "per_relazione")
    vuoi = lambda k: solo is None or k in solo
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
        if vuoi("R1"):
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
 
        if vuoi("R2"):
            # R2 - origine dei consumi e destinazione della produzione (anelli; stesse quote del testo della relazione)
            q = quote_energia(fls, bil, vent)
            fig, ax = plt.subplots(1, 2, figsize=(11.5, 5.6))
            for a, (vals, etich_, col_, tit, centro) in zip(ax, [
                    (q["consumi"], q["e_consumi"], q["c_consumi"], q["t_consumi"], f"{_it(q['cons'] / 1000)} MWh\nconsumati"),
                    (q["prodotta"], q["e_prodotta"], q["c_prodotta"], q["t_prodotta"], f"{_it(q['prod'] / 1000)} MWh\nprodotti")]):
                tieni = [i for i, x_ in enumerate(vals) if x_ >= 0.0005]       # fette sotto lo 0,05% non visibili: omesse
                w, _ = a.pie([vals[i] for i in tieni], colors=[col_[i] for i in tieni], startangle=90, counterclock=False,
                             wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
                for i, wd in zip(tieni, w):
                    ang = np.deg2rad((wd.theta1 + wd.theta2) / 2)
                    if vals[i] >= 0.04:                                         # etichetta dentro l'anello
                        a.text(0.79 * np.cos(ang), 0.79 * np.sin(ang), _it(vals[i], 1, pct=True), ha="center", va="center",
                               fontsize=15, fontweight="bold")
                    else:                                                       # fetta piccola: etichetta fuori
                        a.text(1.17 * np.cos(ang), 1.17 * np.sin(ang), _it(vals[i], 1, pct=True), va="center",
                               ha="left" if np.cos(ang) > 0.05 else ("right" if np.cos(ang) < -0.05 else "center"),
                               fontsize=13, fontweight="bold")
                a.text(0, 0, centro, ha="center", va="center", fontsize=14)
                a.set_title(tit, fontsize=15, fontweight="bold")
                a.legend(w, [etich_[i] for i in tieni], loc="upper center", bbox_to_anchor=(0.5, 0.0), frameon=False,
                         fontsize=13)
            fig.tight_layout()
            salva(fig, "R2_origine_e_destinazione_energia")
 
        if vuoi("R3"):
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
 
        if vuoi("R4"):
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
 
        if vuoi("R5"):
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
 
        if vuoi("R6"):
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
                    ax.annotate(f"L'investimento rientra\ndopo {pb:.{2 if abs(pb - PBP_MAX_ANNI) < 0.1 else 1}f} anni"
                                .replace(".", ","), (pb, 0),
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

        if vuoi("R7"):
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
    alto, basso, lato = _MARGINI_RELAZIONE or (2.5, 2.5, 2.2)
    sez.top_margin, sez.bottom_margin = Cm(alto), Cm(basso)
    sez.left_margin = sez.right_margin = Cm(lato)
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

    stili = {s_.name for s_ in doc.styles}                 # una mascherina può non avere tutti gli stili di Word
    font_stile(doc.styles["Normal"])
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)
    for n, liv in (("Heading 1", 1), ("Heading 2", 2), ("Heading 3", 3)):
        if n not in stili:
            continue
        font_stile(doc.styles[n], grassetto=True)
        doc.styles[n].paragraph_format.space_before = Pt(12 if liv == 1 else 8)
        doc.styles[n].paragraph_format.space_after = Pt(6)
        doc.styles[n].paragraph_format.keep_with_next = True

    nuova_pagina = False                                 # "pb": il titolo che segue inizia su pagina nuova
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
            if f"Heading {b[2]}" in stili:
                h = doc.add_heading(b[1], level=b[2])
            else:                                             # stile assente: paragrafo in grassetto
                h = doc.add_paragraph()
                h.add_run(b[1]).bold = True
                h.paragraph_format.space_before = Pt(12 if b[2] == 1 else 8)
                h.paragraph_format.keep_with_next = True
            for r in h.runs:
                r.font.color.rgb = NERO
                r.font.name = "Times New Roman"
            # niente numerazione automatica dello stile (le mascherine la hanno): il numero è già nel testo
            if nuova_pagina:
                h.paragraph_format.page_break_before, nuova_pagina = True, False
            ppr = h._p.get_or_add_pPr()
            num_pr = ppr.makeelement(qn("w:numPr"), {})
            num_pr.append(num_pr.makeelement(qn("w:numId"), {qn("w:val"): "0"}))
            ppr.insert(0, num_pr)
        elif b[0] == "li":
            if "List Bullet" in stili:
                p = doc.add_paragraph(style="List Bullet")
            else:                                             # stile assente: punto elenco scritto a mano
                p = doc.add_paragraph()
                p.paragraph_format.left_indent, p.paragraph_format.first_line_indent = Cm(0.63), Cm(-0.63)
                p.add_run("•\t").font.color.rgb = NERO
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if len(b) > 2 and b[2]:                           # inizio della voce in grassetto
                r = p.add_run(b[2])
                r.bold, r.font.color.rgb = True, NERO
            r = p.add_run(b[1])
            r.font.color.rgb = NERO
        elif b[0] == "pb":
            nuova_pagina = True
            continue
        elif b[0] == "img2":                             # due figure affiancate, ognuna con la sua didascalia
            t = doc.add_table(rows=2, cols=len(b[1]))
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for j, (f, didascalia) in enumerate(b[1]):
                p = t.cell(0, j).paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                p.add_run().add_picture(f, width=int(larghezza * b[2]))
                q = t.cell(1, j).paragraphs[0]
                q.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = q.add_run(didascalia)
                r.italic, r.font.color.rgb = True, NERO
            for riga in t.rows:
                tr_pr = riga._tr.get_or_add_trPr()
                tr_pr.append(tr_pr.makeelement(qn("w:cantSplit"), {}))
        elif b[0] == "img":
            doc.add_picture(b[1], width=int(larghezza * b[2]))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.paragraphs[-1].paragraph_format.keep_with_next = True
        elif b[0] == "tab":
            _, intestazioni, righe, larghezze = b
            t = doc.add_table(rows=1 + len(righe), cols=len(intestazioni))
            if "Table Grid" in stili:
                t.style = "Table Grid"
            else:                                             # stile assente: bordi sottili su tutte le celle
                tbl_pr = t._tbl.tblPr
                bordi = tbl_pr.makeelement(qn("w:tblBorders"), {})
                for lato in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    bordi.append(bordi.makeelement(qn(f"w:{lato}"), {qn("w:val"): "single", qn("w:sz"): "4",
                                                                    qn("w:space"): "0", qn("w:color"): "000000"}))
                tbl_pr.append(bordi)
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
                    p.paragraph_format.space_after = p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.line_spacing = 1.0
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

    espansi = []                                         # figure affiancate -> una sotto l'altra con la didascalia
    for blocco in blocchi:
        if blocco[0] == "img2":
            for f, didascalia in blocco[1]:
                espansi += [("img", f, min(0.5, 2 * blocco[2])), ("p", didascalia, dict(i=True, c=True, j=False))]
        else:
            espansi.append(blocco)
    corpo, media = [], []
    for blocco in espansi:
        tipo = blocco[0]
        if tipo == "pb":
            corpo.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
            continue
        if tipo == "p":
            _, testo, o = blocco
            jc = "center" if o.get("c") else ("both" if o.get("j", True) else "left")
            corpo.append(par(testo, o.get("b", False), o.get("i", False), jc, o.get("kn", False)))
        elif tipo == "h":
            liv = blocco[2]
            corpo.append(par(blocco[1], b=True, jc="left", kn=True, prima=240 if liv == 1 else 160, dopo=120, outline=liv - 1))
        elif tipo == "li":
            x = par(blocco[1], num=True, dopo=60)
            if len(blocco) > 2 and blocco[2]:                 # inizio della voce in grassetto
                x = x.replace("</w:pPr>", "</w:pPr>" + run(blocco[2], b=True), 1)
            corpo.append(x)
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


def scrivi_relazione_anno_cliente(A, path):
    """Relazione sull'analisi "anno cliente" (GENERA_RELAZIONE_ANNO_CLIENTE): elenco di blocchi (paragrafi, titoli,
    tabelle, figure) scritto in Word. La relazione a 20 anni è scrivi_relazione (sezione 12 bis)."""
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
             + ("non condivisa" if dist else "in rete") + ". ")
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
    titolo(f"{sez} Superficie necessaria" + ("" if in_aderenza() else " e schema del campo"), 2)
    sup, beta, h_sole = stima_superficie(det[0], A["lat"])
    if in_aderenza():
        testo_s, (int_s, righe_s, larg_s) = superficie_aderenza(sup, det[0])
        par(testo_s)
        tabella(int_s, righe_s, "Numero di moduli e superficie occupata al variare della potenza del modulo", larghezze=larg_s)
    else:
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
            "interna, recinzione, cabine e fasce di rispetto (condizioni medie di favorevolezza del sito).")
        tabella(["Modulo", "N. moduli", "Potenza installata", "Passo tra le file", "Ingombro del campo", "Terreno a terra"],
                [[f"{x.potenza_modulo_W} W", _it(x.numero_moduli), f"{_it(x.potenza_installata_kWp, 1)} kWp",
                  f"{_it(x.passo_file_m, 1)} m", f"{_it(x.larghezza_campo_m)} x {_it(x.profondita_campo_m)} m",
                  f"{_it(x.terreno_a_terra_m2)} m² ({_it(x.terreno_a_terra_m2 / 10000, 2)} ha)"] for x in sup.itertuples()],
                "Numero di moduli e superficie necessaria al variare della potenza del modulo",
                larghezze=[1.9, 2.0, 2.6, 2.4, 3.4, 4.2])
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
#  12 bis. RELAZIONE A 20 ANNI (Word)
# #####################################################################################
# Struttura (modello Erre Energie), senza ripetizioni tra i capitoli:
#   1 Obiettivo
#   2 Dati di ingresso: sito e configurazione, consumi, producibilità FV, prezzi
#   3 Metodi: bilancio quartorario, estensione a 20 anni, indicatori, vincoli e scelta degli ottimi
#   4 Risultati
#     4.1 quadro di tutte le configurazioni (mappa, curva spesa-copertura, tabelle per una selezione della griglia)
#     4.2 tutti gli ottimi con i vincoli (tabella)
#     4.3 confronto tra le configurazioni A, B, C, D di RELAZIONE_CONFRONTO (grafici, candidate, effetto dell'accumulo)
#     4.4 disposizione del campo e superficie necessaria (potenza FV delle configurazioni di dettaglio)
#     4.5 ... una sezione per ogni configurazione di RELAZIONE_DETTAGLIO: prestazioni, funzionamento nell'anno, origine e
#         destinazione dell'energia, flusso di cassa, premio sociale (autoconsumo a distanza), CO2
#     ultima: confronto finale tra A, B, C, D
#   5 Conclusioni: una voce per ogni configurazione a confronto
# Figure e tabelle sono numerate in automatico (nel testo i rimandi sono segnaposto sostituiti alla fine).
# Times New Roman 11, interlinea 1,15, tutto nero, nessuna intestazione e piè di pagina; con FILE_MASCHERINA la prima
# pagina della mascherina fa da copertina.
COLORI_LETTERE = ["#1b4f72", "#e08a1e", "#2e8b57", "#7d3c98", "#c0392b", "#7f8c8d", "#b7950b", "#117a65"]


def _n_parola(n):
    return {1: "una", 2: "due", 3: "tre", 4: "quattro", 5: "cinque", 6: "sei", 7: "sette", 8: "otto"}.get(n, str(n))


def _num(x, dec_min=1, dec_max=2):
    """Numero italiano con i decimali che servono (0,45 / 2,0)."""
    for d in range(dec_min, dec_max + 1):
        if abs(round(x, d) - x) < 1e-9:
            return _it(x, d)
    return _it(x, dec_max)


def _elenco(v, e="e"):
    v = [x for x in v if x]
    return v[0] if len(v) == 1 else (", ".join(v[:-1]) + f" {e} " + v[-1] if v else "")


def _elenco_mesi(mesi):
    """['2027-01', '2027-02'] -> 'gennaio e febbraio 2027' (anno indicato una volta per gruppo)."""
    per_anno = {}
    for m in mesi:
        per_anno.setdefault(m[:4], []).append(MESI_IT[int(m[5:7]) - 1])
    return _elenco([f"{_elenco(v)} {a}" for a, v in per_anno.items()])


def _cfg(kwp, kwh, unita=False):
    if unita:
        return f"{_it(kwp)} kWp" + (f" + {_it(kwh)} kWh" if kwh > 0 else "")
    return f"{_it(kwp)}" + (f" + {_it(kwh)}" if kwh > 0 else "")


def relazione_per_configurazioni():
    """True se si scrive la relazione per configurazioni (sezione 12 ter) invece di quella con gli ottimi."""
    return (str(TIPO_RELAZIONE).strip().lower() == "configurazioni"
            and str(CONFIGURAZIONE).strip().lower() == "distanza")


def configurazioni_relazione(g, crit):
    """Configurazioni della relazione: RELAZIONE_CONFRONTO -> elenco [{chiave (kWp, kWh), ruoli}] nell'ordine (lettere A, B,
    C...); RELAZIONE_DETTAGLIO -> sottoinsieme (una voce non a confronto viene aggiunta in fondo). Nessuna simulazione."""
    piu_bess = CON_BESS
    pos = {c.criterio: (float(c.FV_kWp), float(c.BESS_kWh)) for _, c in crit.iterrows()}
    base = g[g.entro_budget & (g.VAN >= VAN_MINIMO_EUR)]
    base = base if len(base) else g[g.entro_budget]
    i_gr = base.sort_values(["autosufficienza_pct", "CAPEX"], ascending=[False, True]).index[0]
    pos["autosufficienza_griglia"] = (float(g.at[i_gr, "FV_kWp"]), float(g.at[i_gr, "BESS_kWh"]))

    def risolvi(v):
        x = _voce_relazione(v)
        if isinstance(x, tuple):
            return (x[0], x[1] if piu_bess else 0.0), "manuale"
        return pos[x], x

    conf = []                                            # [{chiave, ruoli}], nell'ordine di RELAZIONE_CONFRONTO

    def aggiungi(chiave, ruolo):
        for c in conf:
            if c["chiave"] == chiave:
                if ruolo not in c["ruoli"]:
                    c["ruoli"].append(ruolo)
                return c
        conf.append(dict(chiave=chiave, ruoli=[ruolo]))
        return conf[-1]

    for v in RELAZIONE_CONFRONTO or []:
        aggiungi(*risolvi(v))
    n_conf = len(conf)
    det = []
    for v in ([] if relazione_per_configurazioni() else RELAZIONE_DETTAGLIO or []):
        x = _voce_relazione(v)
        if isinstance(x, str) and len(x) == 1 and x in LETTERE:
            c = conf[min(LETTERE.index(x), n_conf - 1)]
        else:
            chiave, ruolo = risolvi(v)
            c = aggiungi(chiave, ruolo)
        if c not in det:
            det.append(c)
    if len(conf) > n_conf:
        print(f"   ! Relazione: {len(conf) - n_conf} configurazioni di RELAZIONE_DETTAGLIO non erano a confronto: aggiunte.")
    if len(conf) > len(LETTERE):
        sys.exit(f"   STOP: troppe configurazioni per la relazione ({len(conf)}): al massimo {len(LETTERE)}.")
    per_conf = relazione_per_configurazioni()
    for i, c in enumerate(conf):
        c["lettera"], c["colore"] = (str(i + 1) if per_conf else LETTERE[i]), COLORI_LETTERE[i % len(COLORI_LETTERE)]
        c["kwp"], c["kwh"] = c["chiave"]
        c["dettaglio"] = per_conf or c in det
    return conf


def prepara_relazione(A):
    """Configurazioni della relazione a 20 anni (configurazioni_relazione), loro simulazione e grafici di dettaglio. Per non
    occupare memoria le serie quartorarie non vengono conservate."""
    conf = configurazioni_relazione(A["g"], A["criteri"])
    det = [c for c in conf if c["dettaglio"]]
    cartella = os.path.join(A["cartella"], "per_relazione")
    os.makedirs(cartella, exist_ok=True)
    print(f"\n[7] RELAZIONE: {len(conf)} configurazioni a confronto, {len(det)} nel dettaglio")
    for c in conf:
        kwp, kwh = c["chiave"]
        r = simula(A["sc"], kwp, kwh)
        c["k"], c["fl"] = valuta(r)
        if c["dettaglio"]:                                   # grafici di dettaglio (serie quartorarie del primo anno)
            c["bil"] = bilancio_mensile(A["sc"], r)
            dir_c = os.path.join(cartella, f"{c['lettera']}_{kwp:g}+{kwh:g}")
            Ac = dict(A, r=r, kpi=c["k"], fl=c["fl"], bilancio=c["bil"], dettaglio=(kwp, kwh))
            c["fig"] = grafici_relazione(Ac, cartella=dir_c, solo={"R1", "R2", "R4", "R6"})
            f01 = os.path.join(dir_c, "01_giornata_media_mensile.png")
            grafico_giornata_media(A["sc"], r, f01, f"Giornata media di ogni mese - primo anno simulato - "
                                                     f"{_cfg(kwp, kwh, True)}")
            c["fig"]["01"] = f01
            c["mensile"] = flussi_mensili(A["sc"], r, bolletta_e_differenza(c["fl"]))
        del r
        print(f"   {c['lettera']}  {_cfg(kwp, kwh, True):<20} {', '.join(c['ruoli']):<40} "
              f"{'dettaglio' if c['dettaglio'] else ''}")
    return dict(conf=conf, det=det, cartella=cartella)


def _frase_ruolo(c, g, cop, n_pbp, vincoli_ok, con_pbp=True):
    """Perché la configurazione c è tra quelle a confronto (es. 'quella con il valore attuale netto più alto')."""
    k = c["k"]
    entro = f" con rientro entro {n_pbp} anni" if vincoli_ok else ""
    nomi_comb = ottimi_combinati()
    f = []
    for ru in c["ruoli"]:
        if ru == "pbp":
            f.append("quella con il tempo di rientro più breve" + (" di tutta la griglia" if k["PbP"] <= g.PbP.min() + 1e-9 else ""))
        elif ru == "van":
            f.append("quella con il valore attuale netto più alto" + (" di tutta la griglia" if k["VAN"] >= g.VAN.max() - 1e-6 else ""))
        elif ru == "capex":
            f.append("quella con l'investimento più basso" + entro)
        elif ru == "autosufficienza":
            f.append(f"quella con l'autosufficienza più alta{entro}")
        elif ru == "autosufficienza_griglia":
            f.append("quella che copre la quota più alta di consumi in assoluto"
                     + (f", con un tempo di ritorno di {_it(k['PbP'], 2)} anni, oltre il limite di {n_pbp}" if con_pbp and
                        (k["PbP"] > PBP_MAX_ANNI or np.isnan(k["PbP"])) else ""))
        elif ru == "target":
            if k["autosufficienza_pct"] >= AUTOSUFFICIENZA_TARGET - 1e-9:
                f.append(f"la più economica che copre il {_it(AUTOSUFFICIENZA_TARGET, 0, pct=True)} dei consumi{entro}")
            else:
                f.append(f"quella con l'autosufficienza più alta{entro} (il {_it(AUTOSUFFICIENZA_TARGET, 0, pct=True)} "
                         "non è raggiungibile)")
        elif ru == "min_immessa":
            f.append("quella che immette in rete meno energia" + (" senza premio" if str(CONFIGURAZIONE).strip().lower() ==
                                                                   "distanza" else ""))
        elif ru == "ginocchio":
            f.append("quella in cui la curva investimento-autosufficienza cambia pendenza")
        elif ru in nomi_comb:
            f.append(f"quella individuata {_descrizione_criterio(ru, 'autosufficienza', breve=True)}")
        else:
            f.append("configurazione indicata per il confronto")
    return _elenco(f)


TITOLI_RUOLI = {"pbp": "Ritorno più rapido", "capex": "Investimento minimo", "van": "Massimo guadagno complessivo",
                "target": "Copertura richiesta dei consumi", "autosufficienza": "Copertura dei consumi più alta",
                "autosufficienza_griglia": "Copertura dei consumi più alta", "assoluto": "Miglior compromesso tra tutti gli indicatori",
                "finanziario": "Miglior compromesso economico", "energetico": "Miglior compromesso energetico",
                "min_immessa": "Minima energia venduta senza premio", "ginocchio": "Equilibrio tra investimento e copertura",
                "manuale": "Configurazione indicata"}
BREVI_RUOLI = {"pbp": "rientro più rapido", "capex": "investimento minimo", "van": "massimo guadagno",
               "target": "copertura richiesta", "autosufficienza": "massima copertura", "autosufficienza_griglia": "massima copertura",
               "assoluto": "ottimo assoluto", "finanziario": "ottimo finanziario", "energetico": "ottimo energetico",
               "min_immessa": "minima energia non condivisa", "ginocchio": "equilibrio investimento/copertura"}


def grafici_relazione_globali(A, rel, cartella):
    """Grafici della relazione su tutta la griglia e sul confronto tra le configurazioni A, B, C...
    Ritorna {chiave: percorso}; un grafico che non ha senso per la griglia (es. mappa con una sola taglia) non c'è."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.colors import LinearSegmentedColormap
    g, conf = A["g"], rel["conf"]
    os.makedirs(cartella, exist_ok=True)
    out = {}
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    N = PBP_MAX_ANNI
    pct = lambda v, d=1: _it(v, d, pct=True)

    def salva(fig, chiave):
        f = os.path.join(cartella, chiave + ".png")
        fig.tight_layout()
        fig.savefig(f, dpi=200, facecolor="white")
        plt.close(fig)
        out[chiave] = f

    rc = {"font.family": "serif", "font.serif": ["Times New Roman", "Liberation Serif", "DejaVu Serif"], "font.size": 12,
          "axes.edgecolor": "#333", "axes.linewidth": 0.8, "axes.titlesize": 13, "axes.titleweight": "bold",
          "axes.grid": False, "figure.dpi": 100}
    with plt.rc_context(rc):
        # G1 - producibilità specifica anno per anno (kWh per kWp, meteo dell'anno) e resa dei moduli
        c0 = conf[0]
        fl = c0["fl"]
        if len(fl) > 1 and c0["kwp"] > 0:
            spec = fl.produzione_kWh / c0["kwp"]
            resa = (1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * np.arange(len(fl))) * 100
            fig, ax = plt.subplots(figsize=(7.4, 4.4))
            ax.bar(fl.anno, spec, color="#f2c230", width=.72, label="Producibilità simulata (meteo di ogni anno)")
            ax.set_ylim(0, max(spec.max() * 1.12, 100))
            ax.set_ylabel("Producibilità [kWh per kWp installato]")
            ax.set_xlabel("Anno di esercizio")
            ax.set_xticks(fl.anno[::2])
            ax.grid(axis="y", alpha=.25)
            ax.spines[["top"]].set_visible(False)
            ax2 = ax.twinx()
            ax2.plot(fl.anno, resa, color="#1b4f72", lw=2.4, ls="--", label="Resa dei moduli rispetto al nuovo [%]")
            ax2.set_ylim(min(70, resa.min() - 5), 102)
            ax2.set_ylabel("Resa dei moduli [%]")
            ax2.spines[["top"]].set_visible(False)
            h1, l1 = ax.get_legend_handles_labels()
            h2, l2 = ax2.get_legend_handles_labels()
            ax.legend(h1 + h2, l1 + l2, loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=1, frameon=False, fontsize=11)
            ax.set_title("Producibilità del fotovoltaico negli anni")
            salva(fig, "G1_producibilita")

        # G2 - mappa della griglia: autosufficienza (colore), linea del payback massimo, linea del target
        fv, be = sorted(g.FV_kWp.unique()), sorted(g.BESS_kWh.unique())
        if len(fv) >= 2 and len(be) >= 2:
            AS = g.pivot_table(index="BESS_kWh", columns="FV_kWp", values="autosufficienza_pct").reindex(index=be, columns=fv).values * 100
            PB = g.pivot_table(index="BESS_kWh", columns="FV_kWp", values="PbP").reindex(index=be, columns=fv).values
            PB = np.where(np.isnan(PB), 1e3, PB)
            fig, ax = plt.subplots(figsize=(7.2, 5.6))
            cm = LinearSegmentedColormap.from_list("c", ["#f4f1e8", "#cfe3c3", "#7fbf9b", "#2f8f8f", "#1b4f72", "#0c2a45"])
            v0, v1 = np.floor(np.nanmin(AS) / 5) * 5, np.ceil(np.nanmax(AS) / 5) * 5
            pc_ = ax.pcolormesh(fv, be, AS, cmap=cm, vmin=v0, vmax=max(v1, v0 + 5), shading="nearest")
            cb = fig.colorbar(pc_, ax=ax, pad=0.02)
            cb.set_label("Quota dei consumi coperta [%]")
            note = []
            if PB.min() < N < PB.max():
                cs = ax.contour(fv, be, PB, levels=[N], colors=["#d35400"], linewidths=[2.6])
                ax.clabel(cs, fmt={N: f"Rientro in {_num(N, 0, 1)} anni"}, fontsize=10.5, inline=True, colors="#d35400")
                lato = "destra" if g[g.PbP <= N].FV_kWp.mean() >= g[~(g.PbP <= N)].FV_kWp.mean() else "sinistra"
                note.append(f"Linea arancione: a {lato} il rientro è entro {_num(N, 0, 1)} anni.")
                out["_lato_mappa"] = lato
            t = AUTOSUFFICIENZA_TARGET * 100
            if np.nanmin(AS) < t < np.nanmax(AS):
                cs = ax.contour(fv, be, AS, levels=[t], colors="white", linewidths=1.6, linestyles=":")
                ax.clabel(cs, fmt={t: f"copertura {_it(t, 0)}%"}, fontsize=10.5, colors="white")
                note.append(f"Linea bianca punteggiata: copertura del {_it(t, 0)}%.")
            des = AUTOSUFFICIENZA_DESIDERATA
            if des and np.nanmax(AS) < des * 100:
                note.append(f"Nessuna configurazione arriva {'all' if str(round(des * 100)).startswith(('8', '11')) else 'al'}"
                            f"{chr(39) if str(round(des * 100)).startswith(('8', '11')) else ' '}{_it(des * 100, 0)}%.")
            dx = max((fv[1] - fv[0]) / 2, (fv[-1] - fv[0]) * 0.02)
            dy = max((be[1] - be[0]) / 2, (be[-1] - be[0]) * 0.02)
            for c in conf:
                ax.scatter(c["kwp"], c["kwh"], s=90, c="white", edgecolors=c["colore"], linewidths=2.4, zorder=5)
                a_sx = c["kwp"] > fv[0] + dx
                ax.annotate(c["lettera"], (c["kwp"], c["kwh"]), xytext=(-12 if a_sx else 12, 0), textcoords="offset points",
                            fontsize=12, fontweight="bold", ha="right" if a_sx else "left", va="center", zorder=6)
            xs, ys = [c["kwp"] for c in conf] + fv, [c["kwh"] for c in conf] + be
            ax.set_xlim(min(xs) - dx * 1.1, max(xs) + dx * 1.1)
            ax.set_ylim(min(ys) - dy * 1.1, max(ys) + dy * 1.1)
            ax.set_xlabel("Potenza del fotovoltaico [kWp]")
            ax.set_ylabel("Capacità della batteria [kWh]")
            ax.set_title("Ogni punto è una configurazione: più è scuro, più consumi sono coperti", fontsize=12)
            if note:
                ax.text(0.02, 0.04, "\n".join(note), transform=ax.transAxes, fontsize=10.5, va="bottom",
                        bbox=dict(fc="white", ec="#999", alpha=.9, pad=4))
            salva(fig, "G2_mappa_configurazioni")

        # G3 - massima autosufficienza ottenibile per ogni livello di investimento
        if len(g) >= 3:
            fig, ax = plt.subplots(figsize=(7.2, 4.6))

            def gradino(d):
                d = d.sort_values("CAPEX")
                return d.CAPEX / 1000, d.autosufficienza_pct.cummax() * 100
            x, y = gradino(g)
            ax.step(x, y, where="post", color="#9a9a9a", lw=2.4, label="Senza limiti sul tempo di rientro")
            ok = g[g.PbP <= N]
            if len(ok):
                x, y = gradino(ok)
                ax.step(x, y, where="post", color="#e08a1e", lw=2.8, label=f"Rientro entro {_num(N, 0, 1)} anni")
            xs = list(g.CAPEX / 1000) + [c["k"]["CAPEX"] / 1000 for c in conf]
            ys = list(g.autosufficienza_pct * 100) + [c["k"]["autosufficienza_pct"] * 100 for c in conf]
            linee = sorted({v for v in (AUTOSUFFICIENZA_TARGET, AUTOSUFFICIENZA_DESIDERATA) if v})
            x0 = min(xs) - (max(xs) - min(xs)) * 0.04
            for v in linee:
                ax.axhline(v * 100, color="k", lw=1, ls="--" if v == AUTOSUFFICIENZA_TARGET else "-")
                ax.text(x0 + (max(xs) - min(xs)) * 0.01, v * 100 + 0.6, f"obiettivo {_it(v * 100, 0)}%", fontsize=11)
            rx = max(max(xs) - min(xs), 1e-9)
            pp = [(c["k"]["CAPEX"] / 1000, c["k"]["autosufficienza_pct"] * 100) for c in conf]
            for c, (px, yy) in zip(conf, pp):
                k = c["k"]
                ax.scatter(px, yy, s=110, c=c["colore"], edgecolors="white", zorder=5)
                vicini = [qy for qx, qy in pp if (qx, qy) != (px, yy) and abs(qx - px) < 0.12 * rx and abs(qy - yy) < 4]
                # due punti vicini: l'etichetta del più basso va sotto, quella del più alto sopra
                dy_ = -6 if not vicini else (-30 if any(qy > yy for qy in vicini) else 4)
                ax.annotate(f"{c['lettera']}: {pct(k['autosufficienza_pct'])}\n{_it(k['CAPEX'] / 1000)} mila €",
                            (k["CAPEX"] / 1000, yy), xytext=(10, dy_), textcoords="offset points", fontsize=10.5, ha="left",
                            bbox=dict(fc="white", ec="none", alpha=0.8, pad=1), zorder=6)
            ax.set_xlim(x0, max(xs) + (max(xs) - min(xs)) * 0.18)
            ax.set_ylim(max(min(ys) - 4, 0), max(ys + [v * 100 for v in linee]) + 4)
            ax.set_xlabel("Investimento [migliaia di €]")
            ax.set_ylabel("Quota dei consumi coperta [%]")
            ax.set_title("Quanto si spende per coprire una certa quota dei consumi", fontsize=12.5)
            ax.grid(alpha=.25)
            ax.spines[["top", "right"]].set_visible(False)
            ax.legend(loc="lower right", frameon=False, fontsize=10.5)
            salva(fig, "G3_investimento_e_copertura")

        if len(conf) >= 2:
            n = len(conf)
            etich = [f"{c['lettera']}  {_cfg(c['kwp'], c['kwh'])}" for c in conf]
            colori = [c["colore"] for c in conf]
            # G4 - confronto diretto: investimento, consumi coperti, VAN
            fig, axs = plt.subplots(1, 3, figsize=(7.4, 1.2 + 0.58 * n), sharey=True)
            for ax, (tit, f, fmt) in zip(axs, [("Investimento\n[migliaia di €]", lambda k: k["CAPEX"] / 1000, lambda v: _it(v)),
                                              ("Consumi coperti\n[%]", lambda k: k["autosufficienza_pct"] * 100, lambda v: _it(v, 1) + "%"),
                                              (f"Guadagno netto a {VITA_UTILE} anni (VAN)\n[migliaia di €]",
                                               lambda k: k["VAN"] / 1000, lambda v: _it(v))]):
                v = [f(c["k"]) for c in conf]
                ax.barh(range(n), v, color=colori, height=.62)
                m = max(max(abs(x) for x in v), 1e-9)
                for i, x in enumerate(v):
                    ax.text(max(x, 0) + m * 0.01, i, fmt(x), va="center", fontsize=11, fontweight="bold")
                ax.set_xlim(min(0, min(v) * 1.1), m * 1.32)
                ax.set_title(tit, fontsize=11, fontweight="normal")
                ax.set_xticks([])
                ax.spines[["top", "right", "bottom"]].set_visible(False)
                ax.axvline(0, color="#333", lw=0.8)
            axs[0].set_yticks(range(n))
            axs[0].set_yticklabels(etich, fontsize=11)
            axs[0].invert_yaxis()
            axs[0].tick_params(axis="y", length=0)
            pb = "; ".join(f"{('config. ' + c['lettera'] + ':') if c['lettera'].isdigit() else c['lettera']} {_it(c['k']['PbP'], 2 if abs(c['k']['PbP'] - N) < 0.1 else 1) if not np.isnan(c['k']['PbP']) else f'oltre {VITA_UTILE}'}"
                           for c in conf)
            fig.text(0.5, 0.01, "Configurazioni indicate come kWp di fotovoltaico + kWh di batteria." + ("\n" if n > 3 else " ")
                     + f"Tempo di rientro [anni]: {pb}.",
                     ha="center", fontsize=9.5)
            fig.tight_layout(rect=(0, .06, 1, 1))
            f_ = os.path.join(cartella, "G4_confronto.png")
            fig.savefig(f_, dpi=200, facecolor="white")
            plt.close(fig)
            out["G4_confronto"] = f_

            # G5 - destinazione dell'energia prodotta (media annua)
            fig, ax = plt.subplots(figsize=(7.2, 1.6 + 0.5 * n))
            if dist:
                a_ = [c["k"]["energia_condivisa_MWh"] for c in conf]
                b_ = [c["k"]["immissione_MWh"] for c in conf]
                la, lb = "Consumata dall'utenza (energia condivisa, con premio)", "Venduta alla rete senza premio"
            else:
                a_ = [c["k"]["autocons_totale_MWh"] for c in conf]
                b_ = [c["k"]["immissione_MWh"] for c in conf]
                la, lb = "Consumata dall'utenza (autoconsumo)", "Venduta alla rete"
            y = range(n)
            ax.barh(y, a_, color="#f2c230", height=.6, label=la)
            ax.barh(y, b_, left=a_, color="#a8c8e8", height=.6, label=lb)
            for i in y:
                ax.text(a_[i] / 2, i, f"{_it(a_[i])} MWh", ha="center", va="center", fontsize=11, fontweight="bold")
                if b_[i] > 0.06 * max(np.add(a_, b_)):
                    ax.text(a_[i] + b_[i] / 2, i, f"{_it(b_[i])} MWh", ha="center", va="center", fontsize=11, fontweight="bold")
            ax.set_yticks(list(y))
            ax.set_yticklabels(etich, fontsize=11)
            ax.invert_yaxis()
            ax.set_xlabel(f"Energia prodotta, media annua sui {VITA_UTILE} anni")
            ax.set_title("Dove va l'energia prodotta", fontsize=12.5)
            ax.spines[["top", "right"]].set_visible(False)
            ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.45 if n <= 2 else -0.2), ncol=1, frameon=False, fontsize=10.5)
            salva(fig, "G5_destinazione_energia")

            # G6 - da dove arriva l'energia consumata (media annua)
            fig, ax = plt.subplots(figsize=(7.2, 1.6 + 0.5 * n))
            dd, bb, aa, rr = [], [], [], []
            for c in conf:
                d_, b_x, ar = ripartizione_consumi(c["k"])
                dd.append(d_), bb.append(b_x), aa.append(ar), rr.append(c["k"]["prelievo_MWh"])
            ax.barh(y, dd, color="#f2c230", height=.6, label="Dal fotovoltaico, direttamente")
            ax.barh(y, bb, left=dd, color="#2e8b57", height=.6, label="Dalla batteria")
            sx = np.add(dd, bb)
            if max(aa) > 0:
                ax.barh(y, aa, left=sx, color="#a569bd", height=.6, label="Dalla batteria con energia acquistata (arbitraggio)")
                sx = sx + np.asarray(aa)
            ax.barh(y, rr, left=sx, color="#9aa5b1", height=.6, label="Dalla rete")
            tot_ = max(sx + np.asarray(rr))
            for i in y:
                for x0_, w_, col in ((0, dd[i], "black"), (dd[i], bb[i], "white"), (sx[i], rr[i], "black")):
                    if w_ > 0.07 * tot_:
                        ax.text(x0_ + w_ / 2, i, f"{_it(w_)} MWh", ha="center", va="center", fontsize=10.5, fontweight="bold",
                                color=col)
            ax.set_yticks(list(y))
            ax.set_yticklabels(etich, fontsize=11)
            ax.invert_yaxis()
            ax.set_xlabel(f"Consumi del cliente, media annua sui {VITA_UTILE} anni")
            ax.set_xlim(0, tot_ * 1.06)
            ax.set_title("Da dove arriva l'energia consumata", fontsize=12.5)
            ax.spines[["top", "right"]].set_visible(False)
            ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.45 if n <= 2 else -0.22), ncol=3, frameon=False, fontsize=10.5)
            salva(fig, "G6_origine_consumi")
    return out


def ripartizione_consumi(k):
    """Consumi coperti dall'impianto [MWh/anno]: (dal FV direttamente, dalla batteria, arbitraggio). In autoconsumo a
    distanza i consumi coperti sono l'energia condivisa (calcolata ora per ora), divisa tra FV diretto e batteria in
    proporzione ai flussi quartorari, così che FV + batteria + rete = consumi."""
    d, b, ar = k["autocons_diretto_MWh"], k["autocons_bess_MWh"], k.get("arbitraggio_MWh", 0.0)
    if str(CONFIGURAZIONE).strip().lower() == "distanza" and d + b > 0:
        c = k["energia_condivisa_MWh"]
        return c * d / (d + b), c * b / (d + b), ar
    return d, b, ar


def scrivi_relazione(A, path):
    """Relazione a 20 anni secondo il modello (struttura in testa alla sezione 12 bis)."""
    import re
    rel = A.get("relazione") or prepara_relazione(A)
    conf, det_c = rel["conf"], rel["det"]
    k0, g, crit = A["kpi"], A["g"], A["criteri"]
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    con_bess = CON_BESS
    singole = not A["matrici"]                          # configurazioni scelte dall'utente: niente griglia né ottimi
    n_anni = VITA_UTILE
    anni_txt = f"{ANNO_INIZIO}-{ANNO_INIZIO + n_anni - 1}"
    st, bil0 = A["storico"], A["bilancio"]
    N = _num(PBP_MAX_ANNI, 0, 1)
    vincoli_ok = crit.attrs.get("vincoli_economici", True)
    arb = con_bess and arbitraggio_attivo() and any(c["fl"].scarica_arbitraggio_kWh.sum() > 0 for c in conf)
    FG = grafici_relazione_globali(A, rel, os.path.join(rel["cartella"], "generali"))
    L = {c["lettera"]: c for c in conf}
    by_ruolo = {}
    for c in conf:
        for ru in c["ruoli"]:
            by_ruolo.setdefault(ru, c)
    pct = lambda v, d=1: _it(v, d, pct=True)
    eur = lambda v: f"{_it(v)} €"
    pb = lambda v, d=1: _it(v, d) if not np.isnan(v) else f"oltre {n_anni}"
    pbx = lambda v: pb(v, 2 if not np.isnan(v) and abs(v - PBP_MAX_ANNI) < 0.1 else 1)   # 7,04 non diventa 7,0
    nome = lambda c, u=True: f"{c['lettera']} ({_cfg(c['kwp'], c['kwh'], u)})"
    blocchi, n_fig, n_tab, etichette = [], [0], [0], {}
    elisione = re.compile(r"\b(il|del|al|dal) (?=(?:8[\d.,]*|11(?:,\d+)?|1(?:,\d+)?)%)")

    def par(testo, grassetto=False, corsivo=False, centrato=False, kn=False):
        testo = elisione.sub(lambda m: {"il": "l'", "del": "dell'", "al": "all'", "dal": "dall'"}[m.group(1)], testo)
        testo = re.sub(r"\b([Ll])a autosufficienza", r"\1'autosufficienza", testo)
        testo = re.sub(r"\b(della|alla|dalla|nella|sulla) autosufficienza", lambda m: m.group(1)[:-1] + "'autosufficienza", testo)
        testo = re.sub(r"\b([Uu])na autosufficienza", r"\1n'autosufficienza", testo)
        blocchi.append(("p", testo, dict(b=grassetto, i=corsivo, c=centrato, j=True, kn=kn)))

    def titolo(testo, livello=1):
        blocchi.append(("h", testo, livello))

    def punto(testo, prefisso=""):
        testo = elisione.sub(lambda m: {"il": "l'", "del": "dell'", "al": "all'", "dal": "dall'"}[m.group(1)], testo)
        blocchi.append(("li", testo, prefisso))

    def figura(chiave, file, didascalia, frazione=1.0):
        file = [f for f in (file if isinstance(file, list) else [file]) if f and os.path.exists(f)]
        if not file:
            return False
        n_fig[0] += 1
        etichette["F:" + chiave] = n_fig[0]
        for f in file:
            blocchi.append(("img", f, frazione))
        par(f"Figura {n_fig[0]} - {didascalia}", corsivo=True, centrato=True)
        return True

    def tabella(chiave, intestazioni, righe, didascalia, larghezze=None):
        n_tab[0] += 1
        etichette["T:" + chiave] = n_tab[0]
        par(f"Tabella {n_tab[0]} - {didascalia}", corsivo=True, centrato=True, kn=True)
        blocchi.append(("tab", intestazioni, righe, larghezze))

    F = lambda k: f"«F:{k}»"
    T = lambda k: f"«T:{k}»"

    # ---- intestazione (solo senza mascherina: con la mascherina la copertina riporta già titolo e dati)
    if _NOTA_ANTEPRIMA:
        par(_NOTA_ANTEPRIMA, grassetto=True)
    if not (FILE_MASCHERINA and os.path.exists(FILE_MASCHERINA)):
        par("RELAZIONE TECNICO-ECONOMICA", grassetto=True, centrato=True)
        par(("IMPIANTO FOTOVOLTAICO CON SISTEMA DI ACCUMULO" if con_bess else "IMPIANTO FOTOVOLTAICO")
            + (" IN AUTOCONSUMO A DISTANZA" if dist else "") + ("" if singole else " - VALUTAZIONE DELLE CONFIGURAZIONI OTTIMALI"),
            grassetto=True, centrato=True)
        par(f"Sito: {INDIRIZZO or A['sito']}" + (f" - Committente: {COMMITTENTE}" if COMMITTENTE else ""), centrato=True)
        par(f"Data: {date.today():%d/%m/%Y}", centrato=True)

    # ===================================================================== 1. OBIETTIVO
    titolo("1. Obiettivo")
    par("La relazione valuta, sul piano tecnico ed economico, un impianto fotovoltaico"
        + (" abbinato a un sistema di accumulo elettrochimico (BESS)" if con_bess else "")
        + (" a beneficio delle utenze " if dist else " a servizio delle utenze ")
        + (f"di {COMMITTENTE}" if COMMITTENTE else "del committente")
        + (", in configurazione di autoconsumo a distanza" if dist else "") + ". "
        + f"L'impianto è situato presso {INDIRIZZO or A['sito']}. "
        + ((f"Sono analizzate {_n_parola(len(conf))} configurazioni: " if len(conf) > 1 else "È analizzata la configurazione ")
           + _elenco([f"{c['lettera']}, {_cfg(c['kwp'], c['kwh'], True)}" if len(conf) > 1 else _cfg(c['kwp'], c['kwh'], True)
                      for c in conf]) + ". Per ciascuna si calcolano investimento, quota dei consumi coperta, tempo di ritorno e "
           f"valore attuale netto sull'intera vita utile di {n_anni} anni." if singole else
           f"Lo scopo è individuare le combinazioni di potenza "
        + ("fotovoltaica e capacità di accumulo" if con_bess else "fotovoltaica")
        + " più adatte ai diversi obiettivi, confrontando investimento, quota dei consumi coperta, tempo di ritorno e "
        f"valore attuale netto sull'intera vita utile di {n_anni} anni."))
    des = AUTOSUFFICIENZA_DESIDERATA
    if not singole:
        par("Il documento risponde a tre domande:")
        punto("quale configurazione conviene scegliere, a seconda dell'obiettivo che si vuole privilegiare (investimento "
              "minimo, ritorno rapido, massimo guadagno, massima copertura dei consumi);")
        soglie = sorted({round(v * 100) for v in (AUTOSUFFICIENZA_TARGET, des) if v})
        punto(f"se un'autosufficienza elevata, pari al {'-'.join(str(v) for v in soglie)}% dei consumi, è raggiungibile e a "
              "quale costo;")
        punto(f"quanto costa e quanto rende la copertura più alta, entro un tempo di ritorno semplice di {N} anni.")
    par("Per \"autosufficienza\" si intende la quota dei consumi coperta con energia condivisa, cioè l'energia che "
        "l'impianto immette in rete nella stessa ora in cui le utenze la consumano." if dist else
        "Per \"autosufficienza\" si intende la quota dei consumi coperta dall'impianto, direttamente o tramite l'accumulo.")

    # ===================================================================== 2. DATI DI INGRESSO
    titolo("2. Dati di ingresso")
    titolo("2.1 Sito e configurazione di autoconsumo a distanza" if dist else "2.1 Sito e configurazione dell'impianto", 2)
    if dist:
        par(f"Il sito si trova alle coordinate {_it(A['lat'], 4)} N, {_it(A['lon'], 4)} E. Nella configurazione di "
            "autoconsumo a distanza tutta l'energia prodotta è immessa in rete e venduta al prezzo di mercato; "
            "sull'energia condivisa con le utenze del committente è riconosciuto un premio. La parte di premio relativa "
            f"all'energia condivisa fino al {pct(QUOTA_PREMIO_PRODUTTORE, 0)} dell'energia immessa resta al produttore; "
            "quella eccedente deve essere destinata a finalità sociali ed è quindi esclusa dai flussi di cassa, dal "
            "valore attuale netto e dal tempo di ritorno.")
    else:
        par(f"Il sito si trova alle coordinate {_it(A['lat'], 4)} N, {_it(A['lon'], 4)} E. L'impianto è installato nel "
            "sito del committente: l'energia prodotta alimenta prima di tutto i consumi, riducendo l'energia acquistata "
            "dalla rete, e l'eccedenza è venduta al prezzo di mercato.")

    titolo("2.2 Consumi elettrici", 2)
    mesi0 = bil0[bil0.mese != "TOTALE"]
    m_max, m_min = mesi0.loc[mesi0.consumo_kWh.idxmax()], mesi0.loc[mesi0.consumo_kWh.idxmin()]
    notte = A["dim_bess"]
    notte_media = notte[(notte.base == "consumo notturno") & (notte.statistica == "media")].energia_kWh.iloc[0]
    periodo = f"dal {st.index[0]:%d/%m/%Y} al {st.index[-1]:%d/%m/%Y}"
    E_cons = st.values.sum() / 1000
    par(f"I consumi quartorari forniti dal committente, sommati su tutti i punti di prelievo, ammontano a {_it(E_cons, 1)} "
        f"MWh nel periodo {periodo}, con una potenza massima prelevata di {_it(st.values.max() / DT, 1)} kW. Il profilo "
        f"varia molto nel corso dell'anno: nel primo anno simulato il mese con i consumi più alti è "
        f"{MESI_IT[int(m_max.mese[5:7]) - 1]}, quello con i consumi più bassi {MESI_IT[int(m_min.mese[5:7]) - 1]}. "
        f"Si consumano in media {_it(notte_media)} kWh per notte: è l'energia che un accumulo può fornire spostando la "
        "produzione diurna in eccesso.")
    fl0 = conf[0]["fl"]
    modo = str(MODALITA_CRESCITA_CONSUMI).strip().lower()
    testo = (f"Per simulare {n_anni} anni di esercizio i consumi misurati sono estesi con un ricampionamento: ogni giorno "
             "simulato riproduce un giorno reale dello stesso tipo (feriale, sabato o festivo) e della stessa stagione, "
             "scelto a caso tra quelli misurati. ")
    if modo == "costante" and AUMENTO_CONSUMI:
        testo += (f"Ai consumi misurati è applicato un aumento del {_num(AUMENTO_CONSUMI * 100, 0, 1)}%"
                  + (f", {MOTIVO_AUMENTO_CONSUMI.strip().rstrip('.')}" if MOTIVO_AUMENTO_CONSUMI else "") + ". "
                  "L'aumento è applicato una sola volta, dal primo anno, e poi i consumi restano stabili per tutta la vita "
                  "utile: non si ipotizzano ulteriori crescite. ")
    elif modo != "costante":
        testo += f"Sono stati considerati i {descrizione_crescita()}. "
    testo += (f"I consumi annui simulati sono quindi di circa {_it(fl0.consumo_kWh.iloc[0] / 1000)} MWh"
              + (f", contro i {_it(E_cons, 1)} MWh misurati." if abs(fl0.consumo_kWh.iloc[0] / 1000 - E_cons) > 0.05 else ".")
              if modo == "costante" else
              f"I consumi annui passano da {_it(fl0.consumo_kWh.iloc[0] / 1000, 1)} MWh nel {ANNO_INIZIO} a "
              f"{_it(fl0.consumo_kWh.iloc[-1] / 1000, 1)} MWh nel {ANNO_INIZIO + n_anni - 1}.")
    par(testo)

    titolo("2.3 Producibilità fotovoltaica", 2)
    prod_med = np.mean(list(A["anni_meteo"].values()))
    esp = {0: "a sud", -90: "a est", 90: "a ovest", -45: "a sud-est", 45: "a sud-ovest", 180: "a nord", -180: "a nord"}
    tq = sum(f["quota"] for f in FALDE)

    def falda(f):
        e = esp.get(int(round(f["azimut"])), f"con azimut {_it(f['azimut'])}°")
        i = ("con inclinazione ottimale calcolata da PVGIS" if f.get("inclinazione") is None else
             f"inclinata di {_it(f['inclinazione'])}°")
        return f"esposta {e} e {i}" if not e.startswith("con") else f"{e} e {i}"
    fd = ("con falda " + falda(FALDE[0]) if len(FALDE) == 1 else
          f"con {len(FALDE)} falde (" + "; ".join(f"{pct(f['quota'] / tq, 0)} della potenza {falda(f)}" for f in FALDE) + ")")
    inv = ""
    if RAPPORTO_AC_DC and RAPPORTO_AC_DC < 1:
        inv = (f" Il rapporto tra potenza dell'inverter e quella dei moduli è {_num(RAPPORTO_AC_DC, 2)}. La scelta ha due "
               "motivi: riduce il costo dell'inverter e fa lavorare l'inverter più a lungo vicino alla sua potenza "
               "nominale, dove il rendimento è più alto.")
    par(f"La produzione è stimata con il servizio PVGIS (banca dati PVGIS-SARAH3), che fornisce la produzione oraria "
        f"storica degli anni {min(A['anni_meteo'])}-{max(A['anni_meteo'])} per le coordinate del sito, {fd}, "
        f"ombreggiamento dell'orizzonte e perdite di sistema del {_num(PERDITE_SISTEMA_PCT, 0, 1)}%. La producibilità "
        f"media è di {_it(prod_med)} kWh/kWp all'anno. "
        + ("Per ogni anno simulato si usa il meteo di un anno storico diverso, estratto a caso, per riprodurre la "
           "variabilità reale. " if METEO == "casuale" else "Per tutti gli anni simulati si usa il profilo meteo medio. ")
        + f"La resa dei moduli diminuisce del {_num(DEGRADO_FV_PRIMO_ANNO * 100)}% nel primo anno e dello "
        f"{_num(DEGRADO_FV_ANNUO * 100)}% ogni anno successivo ({'Figura ' + F('produzione') + ', ' if 'G1_producibilita' in FG else ''}"
        f"Tabella {T('decadimento')})." + inv)
    figura("produzione", FG.get("G1_producibilita"), "Producibilità annua del fotovoltaico per kWp installato: barre con "
           "il meteo di ogni anno simulato; tratteggio: resa dei moduli rispetto al nuovo", 0.85)
    sel = sorted({y for y in (1, 5, 10, 15, 20, n_anni) if y <= n_anni})
    resa = lambda y: 1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * (y - 1)
    tabella("decadimento", ["Anno di esercizio", "Resa dei moduli", "Producibilità attesa"],
            [[f"{y}° ({ANNO_INIZIO + y - 1})", pct(resa(y)), f"{_it(prod_med * resa(y))} kWh/kWp"] for y in sel],
            "Decadimento della producibilità nel tempo (producibilità attesa con il meteo medio)", [3.6, 3.4, 4.2])

    titolo("2.4 Prezzi e valorizzazione dell'energia", 2)
    zona_m = A["m_ven"].values.mean() * 1000
    var_v = (f" Il prezzo di vendita varia del {pct(VARIAZIONE_PREZZO_VENDITA)} all'anno." if VARIAZIONE_PREZZO_VENDITA else "")
    if dist:
        par(f"L'energia immessa è venduta al prezzo zonale {ZONA_MERCATO} (GME), con dettaglio quartorario"
            + (f", riscalato a una media di {_it(PREZZO_MEDIO_ANNO1_EUR_MWH, 1)} €/MWh nel primo anno" if PREZZO_MEDIO_ANNO1_EUR_MWH
               else f" (media dell'anno di riferimento {_it(zona_m, 1)} €/MWh)") + "." + var_v
            + " L'energia condivisa è, ora per ora, il minimo tra l'energia immessa dall'impianto e quella consumata dalle "
            f"utenze. Il premio sull'energia condivisa, pari a {_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh, è mantenuto "
            "costante." + (f" Sull'energia condivisa è inoltre considerato un contributo di {_it(CONTRIBUTO_ARERA_EUR_KWH, 4)} "
                           "€/kWh." if CONTRIBUTO_ARERA_EUR_KWH else ""))
    else:
        c_ = COMPONENTI_ACQUISTO
        par(f"L'energia immessa in rete è venduta al prezzo zonale {ZONA_MERCATO} (GME), con dettaglio quartorario (media "
            f"{_it(zona_m, 1)} €/MWh). L'energia prelevata è valorizzata al PUN Index (media "
            f"{_it(A['m_acq'].values.mean() * 1000, 1)} €/MWh) maggiorato delle perdite di rete "
            f"({pct(c_.get('perdite_rete', 0), 0)}) e delle componenti di fornitura, rete, oneri e imposte riportate in "
            f"Tabella {T('componenti')}. Il prezzo di acquisto varia del {pct(VARIAZIONE_PREZZO_ACQUISTO)} all'anno." + var_v
            + (f" All'energia autoconsumata è riconosciuto un incentivo di {_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh."
               if INCENTIVO_AUTOCONSUMO_EUR_KWH else ""))
        tabella("componenti", ["Componente", "Valore"],
                [[n.replace("_", " "), pct(v, 0) if n == "perdite_rete" else f"{_it(v, 4)} €/kWh"] for n, v in c_.items()],
                "Componenti del prezzo di acquisto oltre al PUN", [6.0, 4.0])
    if arb:
        par("È inoltre considerato l'arbitraggio con l'accumulo installato dietro il contatore del committente: ogni giorno, "
            "noti i prezzi del giorno successivo, l'accumulo acquista energia dalla rete nei quarti d'ora più economici e la "
            "restituisce ai consumi nei quarti d'ora più cari, solo nei giorni in cui il prezzo di scarica, ridotto delle "
            f"perdite, supera di almeno {_it(SPREAD_MINIMO_EUR_MWH)} €/MWh il prezzo medio di carica. L'energia acquistata "
            f"occupa al massimo il {pct(ARBITRAGGIO_QUOTA_CAPACITA, 0)} della capacità utile e solo lo spazio lasciato "
            "libero dal fotovoltaico; non è rinnovabile e non riceve premi né incentivi.")

    # ===================================================================== 3. METODI
    titolo("3. Metodi")
    titolo("3.1 Bilancio energetico quartorario", 2)
    if dist:
        par("Per ogni quarto d'ora del periodo si confrontano la produzione dell'impianto e i consumi delle utenze. "
            + ("L'accumulo si carica con la produzione eccedente rispetto ai consumi e si scarica quando i consumi superano "
               "la produzione; tutta l'energia in uscita dall'impianto è immessa in rete. Il calcolo tiene conto della "
               "potenza dell'accumulo, dei limiti di carica, del rendimento e dell'autoscarica." if con_bess else
               "Tutta l'energia prodotta è immessa in rete."))
    else:
        par("Per ogni quarto d'ora del periodo si calcola il bilancio tra produzione e consumi: la produzione alimenta prima "
            "di tutto i consumi (autoconsumo diretto)"
            + ("; l'eccedenza carica l'accumulo e solo la parte residua è immessa in rete; quando la produzione non basta, "
               "i consumi sono coperti prima dall'accumulo e poi dalla rete. Il calcolo tiene conto della potenza "
               "dell'accumulo, dei limiti di carica, del rendimento e dell'autoscarica." if con_bess else
               "; l'eccedenza è immessa in rete e il fabbisogno non coperto è prelevato dalla rete."))
    titolo(f"3.2 Estensione a {n_anni} anni", 2)
    sost = []
    if con_bess and SOSTITUZIONE_A_FINE_VITA:
        sost.append(f"l'accumulo è sostituito quando la capacità residua scende al {pct(SOH_FINE_VITA, 0)}")
    if ANNO_SOSTITUZIONE_INVERTER:
        sost.append(f"gli inverter sono sostituiti al {ANNO_SOSTITUZIONE_INVERTER}° anno")
    par(f"Il calcolo è ripetuto per ognuno dei {n_anni} anni. Ogni anno si simulano il degrado dei moduli"
        + (", l'invecchiamento dell'accumulo" if con_bess else "") + " e i costi di esercizio"
        + (f" (in aumento del {pct(INFLAZIONE_OPEX)} all'anno)" if INFLAZIONE_OPEX else "") + "."
        + (" Nel periodo " + _elenco(sost) + "." if sost else ""))
    titolo("3.3 Configurazioni analizzate e indicatori", 2)
    par("Per ciascuna configurazione analizzata si calcolano:")
    if dist:
        voci = [("energia condivisa", "minimo, ora per ora, tra energia immessa dall'impianto ed energia consumata dalle utenze;"),
                ("autosufficienza", "energia condivisa divisa per i consumi;"),
                ("quota di energia condivisa", "energia condivisa divisa per la produzione;"),
                ("energia immessa non condivisa", "energia venduta senza premio;"),
                ("flusso di cassa annuo", "vendita di tutta l'energia immessa più il premio che resta al produttore, al netto "
                                          "dei costi di esercizio" + (" e delle sostituzioni;" if sost else ";"))]
    else:
        voci = [("autoconsumo", "quota della produzione consumata in sito, direttamente o tramite l'accumulo;"),
                ("autosufficienza", "quota dei consumi coperta dall'impianto;"),
                ("energia immessa", "energia prodotta e venduta alla rete;"),
                ("flusso di cassa annuo", "minore spesa per l'energia acquistata più vendita dell'energia immessa"
                                          + (" e incentivo sull'energia autoconsumata" if INCENTIVO_AUTOCONSUMO_EUR_KWH else "")
                                          + ", al netto dei costi di esercizio" + (" e delle sostituzioni;" if sost else ";"))]
    voci += [("tempo di ritorno semplice", "anno in cui i flussi di cassa cumulati recuperano l'investimento;"),
             ("valore attuale netto (VAN)", f"somma dei flussi di cassa dei {n_anni} anni, attualizzati al "
                                            f"{pct(TASSO_ATTUALIZZAZIONE)}, meno l'investimento.")]
    for a_, b_ in voci:
        punto(" " + b_, prefisso=a_ + ":")
    if not singole:
        titolo("3.4 Vincoli e scelta delle configurazioni ottime", 2)
        par(f"Sono ammissibili le configurazioni con tempo di ritorno semplice fino a {N} anni e valore attuale netto non "
            f"inferiore a {eur(VAN_MINIMO_EUR)}" + (f", con investimento entro il budget di {eur(BUDGET_CLIENTE_EUR)}" if BUDGET_CLIENTE_EUR
                                                   else "") + ". "
            "Tra tutte le configurazioni ammissibili, attraverso un'analisi dettagliata dei risultati della simulazione e dei "
            "principali indicatori tecnico-economici (investimento, autosufficienza, tempo di ritorno, VAN), si individuano le "
            "soluzioni che offrono il miglior compromesso tra costi e prestazioni per ciascun obiettivo.")

    # ===================================================================== 4. RISULTATI
    titolo("4. Risultati")
    titolo("4.1 Quadro delle configurazioni", 2)
    n_c = len(conf)
    if singole:
        par(("La Tabella " + T("sintesi") + " riassume i risultati delle " + _n_parola(n_c) + " configurazioni" if n_c > 1 else
             "La Tabella " + T("sintesi") + " riassume i risultati della configurazione")
            + f" (valori medi su {n_anni} anni)." + (f" Le Figure {F('confronto')} e {F('destinazione')} le mettono a confronto."
                                                    if n_c > 1 else ""))
        tabella("sintesi", ["Configurazione", "Investimento [€]", "Autosufficienza", "Ritorno [anni]", "VAN [€]"],
                [[(c["lettera"] + "  " if n_c > 1 else "") + _cfg(c["kwp"], c["kwh"], True), _it(c["k"]["CAPEX"]),
                  pct(c["k"]["autosufficienza_pct"]), pb(c["k"]["PbP"]), _it(c["k"]["VAN"])] for c in conf],
                "Risultati principali", [4.8, 3.0, 3.4, 2.6, 2.8])
        if n_c > 1:
            figura("confronto", FG.get("G4_confronto"), "Confronto tra le configurazioni", 0.85)
            figura("destinazione", FG.get("G5_destinazione_energia"), "Destinazione dell'energia prodotta (media annua sui "
                   f"{n_anni} anni)", 0.85)
    else:
        frasi = [f"{c['lettera']} ({_cfg(c['kwp'], c['kwh'])}), {_frase_ruolo(c, g, 'autosufficienza', N, vincoli_ok)}"
                 for c in conf]
        par((f"Le simulazioni riguardano {len(g)} configurazioni" if len(g) > 1 else "La simulazione riguarda una configurazione")
            + (f": potenza fotovoltaica da {_it(g.FV_kWp.min())} a {_it(g.FV_kWp.max())} kWp" if g.FV_kWp.nunique() > 1 else
               f" con potenza fotovoltaica di {_it(g.FV_kWp.iloc[0])} kWp")
            + ((f" e capacità di accumulo da {_it(g.BESS_kWh.min())} a {_it(g.BESS_kWh.max())} kWh" if g.BESS_kWh.nunique() > 1 else
                f" e capacità di accumulo di {_it(g.BESS_kWh.iloc[0])} kWh") if con_bess else "") + ". "
            "Per rendere leggibili i risultati le configurazioni sono indicate come kWp di fotovoltaico"
            + (" + kWh di batteria" if con_bess else "") + ". "
            + (f"{_n_parola(n_c).capitalize()} di esse ricorrono nelle figure e nelle tabelle seguenti: " if n_c > 1 else
               "Nelle figure e nelle tabelle seguenti ricorre la configurazione ")
            + "; ".join(frasi) + ".")
        fv_l, be_l = sorted(g.FV_kWp.unique()), sorted(g.BESS_kWh.unique())
        if "G2_mappa_configurazioni" in FG:
            lato = FG.get("_lato_mappa")
            par(f"La Figura {F('mappa')} mostra tutte le configurazioni analizzate: in orizzontale la potenza del fotovoltaico, "
                "in verticale la capacità della batteria, e il colore indica la quota dei consumi coperta. "
                + (f"La linea arancione separa le configurazioni che rientrano dall'investimento in meno di {N} anni (a {lato}) "
                   "da quelle che impiegano di più. " if lato else
                   (f"Tutte le configurazioni rientrano dall'investimento entro {N} anni. " if (g.PbP <= PBP_MAX_ANNI).all() else
                    f"Nessuna configurazione rientra dall'investimento entro {N} anni. "))
                + (f"Le Tabelle {T('m_aut')}, {T('m_pbp')} e {T('m_van')} riportano i valori numerici per una selezione di "
                   f"configurazioni (valori medi su {n_anni} anni)." if len(g) > 1 else ""))
            figura("mappa", FG["G2_mappa_configurazioni"], "Le configurazioni analizzate: quota dei consumi coperta (colore) e "
                   "tempo di rientro (linea)", 0.8)
        elif len(g) > 1:
            par(f"Le Tabelle {T('m_aut')}, {T('m_pbp')} e {T('m_van')} riportano i valori numerici per una selezione di "
                f"configurazioni (valori medi su {n_anni} anni).")
        if "G3_investimento_e_copertura" in FG:
            sotto = []
            for c in conf:
                al = g[g.CAPEX <= c["k"]["CAPEX"] + 1e-6].autosufficienza_pct.max()
                if c["k"]["autosufficienza_pct"] < al - 0.001:
                    sotto.append(c["lettera"])
            max_g = g.autosufficienza_pct.max()
            if des and max_g < des:
                chiusa = f"la curva sale lentamente e non arriva mai al {_it(des * 100, 0)}%."
            elif des:
                cc = g[g.autosufficienza_pct >= des].sort_values("CAPEX").iloc[0]
                chiusa = (f"la quota del {_it(des * 100, 0)}% si raggiunge con un investimento di almeno {eur(cc.CAPEX)} "
                          f"({_cfg(cc.FV_kWp, cc.BESS_kWh, True)}" + (", con rientro entro " + N + " anni)." if cc.PbP <= PBP_MAX_ANNI
                                                                     else f", tempo di ritorno {pb(cc.PbP)} anni).")
                          )
            else:
                chiusa = f"la quota massima coperta è del {pct(max_g)}."
            par(f"La Figura {F('frontiera')} mette in relazione la spesa con il risultato: per ogni livello di investimento "
                "riporta la quota massima di consumi che si riesce a coprire. "
                + (f"La curva arancione vale per le sole configurazioni che rientrano in {N} anni, quella grigia per tutte. "
                   if (g.PbP <= PBP_MAX_ANNI).any() else "")
                + (f"{'Le configurazioni ' + _elenco(sotto) + ' sono' if len(sotto) > 1 else 'La configurazione ' + sotto[0] + ' è'} "
                   "sotto le curve perché " + ("sono scelte" if len(sotto) > 1 else "è scelta") + " per altri obiettivi e non per "
                   "la massima copertura; " if sotto else "") + chiusa)
            figura("frontiera", FG["G3_investimento_e_copertura"], "Investimento e quota di consumi coperta: il massimo "
                   "ottenibile per ogni livello di spesa", 0.8)
        if len(g) > 1:
            sel_fv = sorted({fv_l[int(round(x))] for x in np.linspace(0, len(fv_l) - 1, min(6, len(fv_l)))})
            sel_be = sorted({be_l[int(round(x))] for x in np.linspace(0, len(be_l) - 1, min(6, len(be_l)))})
            M_a, M_p, M_v = A["matrici"]["Autosufficienza %"], A["matrici"]["PbP"], A["matrici"]["VAN"]
            lw = [2.2] + [min(2.4, 14.4 / max(len(sel_be), 1))] * len(sel_be)
            intest = ["FV \\ BESS"] + ([f"{_it(b)} kWh" for b in sel_be] if con_bess else ["Solo FV"])
            tabella("m_aut", intest, [[f"{_it(p)} kWp"] + [pct(M_a.loc[p, b]) for b in sel_be] for p in sel_fv],
                    "Autosufficienza (copertura dei consumi" + (" con energia condivisa)" if dist else ")"), lw)
            tabella("m_pbp", intest, [[f"{_it(p)} kWp"] + [pb(M_p.loc[p, b]) for b in sel_be] for p in sel_fv],
                    "Tempo di ritorno semplice [anni]", lw)
            tabella("m_van", intest, [[f"{_it(p)} kWp"] + [_it(M_v.loc[p, b] / 1000) for b in sel_be] for p in sel_fv],
                    f"Valore attuale netto a {n_anni} anni [migliaia di €]", lw)
            frasi = []
            p_rif = max(sel_fv)
            if con_bess and len(sel_be) >= 3:
                a_ = [M_a.loc[p_rif, b] for b in sel_be]
                d1, d2 = (a_[1] - a_[0]) * 100, (a_[-1] - a_[-2]) * 100
                frasi.append(f"L'investimento cresce con la taglia dell'impianto e con la capacità dell'accumulo, ma "
                             + ("l'autosufficienza sale sempre meno" if d2 < d1 else "l'autosufficienza sale")
                             + f": ad esempio, con {_it(p_rif)} kWp, passare da {_it(sel_be[0])} a {_it(sel_be[1])} kWh aggiunge "
                             f"{_it(d1, 1)} punti percentuali, da {_it(sel_be[-2])} a {_it(sel_be[-1])} kWh {_it(d2, 1)}.")
            im = g.PbP.idxmin() if g.PbP.notna().any() else None
            if im is not None:
                x = g.loc[im]
                if x.FV_kWp == g.FV_kWp.max() and x.BESS_kWh == g.BESS_kWh.min() and con_bess:
                    frasi.append("Il tempo di ritorno minimo si ha con la taglia massima e l'accumulo minimo")
                else:
                    frasi.append(f"Il tempo di ritorno minimo ({pb(x.PbP)} anni) si ha con {_cfg(x.FV_kWp, x.BESS_kWh, True)}")
            if con_bess and len(be_l) >= 3:
                v_ = g[g.FV_kWp == p_rif].sort_values("BESS_kWh")
                j = int(np.argmax(v_.VAN.values))
                if 0 < j < len(v_) - 1:
                    frasi[-1] += ("; il valore attuale netto si riduce quando l'accumulo supera una certa capacità "
                                  f"(con {_it(p_rif)} kWp, oltre {_it(v_.BESS_kWh.iloc[j])} kWh), perché il costo supplementare "
                                  "non è più compensato dai ricavi.")
                elif j == len(v_) - 1:
                    frasi[-1] += f"; con {_it(p_rif)} kWp il valore attuale netto cresce con l'accumulo in tutta la griglia."
                else:
                    frasi[-1] += (f"; con {_it(p_rif)} kWp il valore attuale netto diminuisce già dal primo aumento "
                                  "dell'accumulo.")
            elif frasi:
                frasi[-1] += "."
            if frasi:
                par(" ".join(frasi))

    # ---- 4.2 ottimi
    if not singole:
        titolo(f"4.2 Configurazioni ottime con tempo di ritorno fino a {N} anni" if vincoli_ok else
               "4.2 Configurazioni ottime", 2)
        for n_ in crit.attrs.get("note", []):
            par(n_.replace("Ottimi calcolati", "Le configurazioni ottime sono state quindi calcolate")
                .replace("ottimi cercati", "le configurazioni ottime sono state quindi cercate"), corsivo=True)
        nomi = _nomi_criteri()
        cv = crit[crit.criterio == "van"].iloc[0]
        cp = crit[crit.criterio == "pbp"].iloc[0]
        let = lambda x: next((c["lettera"] for c in conf if (c["kwp"], c["kwh"]) == (x.FV_kWp, x.BESS_kWh)), None)
        lv, lp = let(cv), let(cp)
        testo = (f"Tra le configurazioni con tempo di ritorno fino a {N} anni, la migliore per ciascun obiettivo è riportata "
                 f"nella Tabella {T('ottimi')}. " if vincoli_ok else
                 f"La migliore configurazione per ciascun obiettivo è riportata nella Tabella {T('ottimi')}. ")
        testo += ((f"La configurazione {lv}, " if lv else "La configurazione ") + f"{_cfg(cv.FV_kWp, cv.BESS_kWh, True)}, è quella "
                  "con il valore attuale netto più alto" + (" dell'intera griglia" if cv.VAN >= g.VAN.max() - 1e-6 else "")
                  + f": investimento {eur(cv.CAPEX)}, autosufficienza {pct(cv.autosufficienza_pct)}, tempo di ritorno "
                  f"{pbx(cv.PbP)} anni, VAN {eur(cv.VAN)}.")
        if (cp.FV_kWp, cp.BESS_kWh) != (cv.FV_kWp, cv.BESS_kWh):
            dvan = cv.VAN - cp.VAN
            testo += (f" Rispetto alla configurazione {(lp + ' ') if lp else ''}({_cfg(cp.FV_kWp, cp.BESS_kWh, True)}), quella "
                      f"con il rientro più rapido, costa {eur(abs(cv.CAPEX - cp.CAPEX))} {'in più' if cv.CAPEX >= cp.CAPEX else 'in meno'}, "
                      f"copre {_it(abs(cv.autosufficienza_pct - cp.autosufficienza_pct) * 100, 1)} punti percentuali di consumi "
                      f"{'in più' if cv.autosufficienza_pct >= cp.autosufficienza_pct else 'in meno'} e rende "
                      f"{eur(abs(dvan))} {'in più' if dvan >= 0 else 'in meno'}, con un tempo di ritorno più lungo di "
                      f"{_it(cv.PbP - cp.PbP, 1)} anni.")
        par(testo)
        tabella("ottimi", ["Ottimo", "FV + accumulo [kWp + kWh]" if con_bess else "FV [kWp]", "Investimento [€]", "Autosuff.",
                           "Ritorno [anni]", "VAN [€]", ("Immessa non condivisa" if dist else "Immessa in rete") + " [MWh/anno]"],
                [[nomi.get(c.criterio, c.criterio), _cfg(c.FV_kWp, c.BESS_kWh), _it(c.CAPEX), pct(c.autosufficienza_pct),
                  pbx(c.PbP), _it(c.VAN), _it(c.immissione_MWh, 1)] for _, c in crit.iterrows()],
                "Configurazioni ottime secondo i diversi obiettivi" + (f" (tempo di ritorno fino a {N} anni)" if vincoli_ok else ""),
                [4.4, 2.6, 2.3, 1.7, 1.6, 2.2, 2.2])

    # ---- 4.3 confronto tra le configurazioni a confronto
    sez = 2 if singole else 3
    if n_c >= 2 and not singole:
        titolo("4.3 Confronto tra le configurazioni candidate", 2)
        lett = _elenco([c["lettera"] for c in conf])
        a0, a1 = conf[0]["k"], conf[-1]["k"]
        dc = a1["CAPEX"] - a0["CAPEX"]
        dp = (a1["autosufficienza_pct"] - a0["autosufficienza_pct"]) * 100
        dv = a1["VAN"] - a0["VAN"]
        piu_b = all(c2["kwh"] >= c1["kwh"] for c1, c2 in zip(conf, conf[1:]))
        par(f"La Figura {F('confronto')} confronta in modo diretto le configurazioni {lett} su investimento, quota dei "
            f"consumi coperta e guadagno netto a {n_anni} anni (VAN). Passando da {conf[0]['lettera']} a {conf[-1]['lettera']} "
            f"la spesa {'cresce' if dc >= 0 else 'diminuisce'} di {eur(abs(dc))}, la copertura "
            f"{'sale' if dp >= 0 else 'scende'} di circa {_it(abs(dp))} punti percentuali e il guadagno netto "
            f"{'aumenta' if dv >= 0 else 'diminuisce'}. La Figura {F('destinazione')} mostra a chi va l'energia prodotta"
            + (": con più batteria una quota maggiore è consumata dall'utenza e meno è venduta alla rete"
               + (" senza premio." if dist else ".") if piu_b and con_bess and conf[-1]["kwh"] > conf[0]["kwh"] else "."))
        figura("confronto", FG.get("G4_confronto"), f"Confronto tra le configurazioni {lett}", 0.85)
        figura("destinazione", FG.get("G5_destinazione_energia"), f"Destinazione dell'energia prodotta nelle "
               f"configurazioni {lett} (media annua sui {n_anni} anni)", 0.85)
        # candidate: ottimi distinti + configurazioni a confronto
        cand, ruoli_c = [], {}
        for _, c in crit.iterrows():
            kk = (float(c.FV_kWp), float(c.BESS_kWh))
            if kk not in cand:
                cand.append(kk)
        extra_c = [c["chiave"] for c in conf if c["chiave"] not in cand]
        cand += extra_c
        ris = A["risultati"]
        righe = []
        for kk in cand:
            x = ris.get(kk) or next(c["k"] for c in conf if c["chiave"] == kk)
            lt = next((c["lettera"] for c in conf if c["chiave"] == kk), "")
            righe.append([(lt + "  " if lt else "") + _cfg(*kk), _it(x["CAPEX"] / 1000, 1), pct(x["autosufficienza_pct"]),
                          pct(x["autoconsumo_pct"]), pbx(x["PbP"]), _it(x["VAN"] / 1000), _it(x["beneficio_anno1"] / 1000, 1)])
        tabella("candidate", ["FV + accumulo" if con_bess else "FV [kWp]", "Investimento [k€]", "Autosuff.",
                              "Quota condivisa sulla produzione" if dist else "Autoconsumo", "Ritorno [anni]", "VAN [k€]",
                              "Flusso di cassa anno 1 [k€]"], righe,
                f"Confronto tra le configurazioni candidate (valori medi su {n_anni} anni; flusso di cassa del primo anno)",
                [2.9, 2.3, 1.9, 2.6, 1.8, 1.9, 2.4])
        fuori = [c["lettera"] for c in conf if c["chiave"] in extra_c]
        par(f"Le configurazioni candidate, riportate nella Tabella {T('candidate')}, sono quelle che risultano ottime per "
            "almeno un obiettivo" + (f" con rientro entro {N} anni" if vincoli_ok else "")
            + (f", più {'la configurazione' if len(fuori) == 1 else 'le configurazioni'} {_elenco(fuori)} a confronto."
               if fuori else "."))
        # effetto dell'accumulo alla potenza FV più ricorrente tra le candidate
        if con_bess:
            from collections import Counter
            p_r = Counter(k_[0] for k_ in cand).most_common(1)[0][0]
            be_r = sorted({k_[1] for k_ in cand if k_[0] == p_r})
            if len(be_r) >= 2:
                xs = [ris.get((p_r, b)) or next(c["k"] for c in conf if c["chiave"] == (p_r, b)) for b in be_r]
                righe = []
                for (b1, x1), (b2, x2) in zip(zip(be_r, xs), zip(be_r[1:], xs[1:])):
                    dpt = (x2["autosufficienza_pct"] - x1["autosufficienza_pct"]) * 100
                    righe.append([f"{_it(b1)} → {_it(b2)} kWh", _it(x2["CAPEX"] - x1["CAPEX"]), _it(dpt, 1),
                                  _it(x2["VAN"] - x1["VAN"]), _it(x2["PbP"] - x1["PbP"], 2),
                                  _it((x2["CAPEX"] - x1["CAPEX"]) / dpt) if dpt > 1e-9 else "-"])
                tabella("bess", [f"Passaggio a {_it(p_r)} kWp", "Investimento in più [€]", "Autosuff. in più [punti]",
                                 "VAN in più [€]", "Tempo di ritorno in più [anni]", "€ per punto di autosuff."], righe,
                        f"Effetto di ogni aumento della capacità dell'accumulo con {_it(p_r)} kWp", [3.4, 2.6, 2.4, 2.4, 2.6, 2.4])
                dv_ = [x2["VAN"] - x1["VAN"] for x1, x2 in zip(xs, xs[1:])]
                if all(v > 0 for v in dv_):
                    t1 = "a ogni aumento della capacità dell'accumulo i ricavi aggiuntivi compensano il costo (il VAN cresce)."
                elif all(v <= 0 for v in dv_):
                    t1 = "ogni aumento della capacità dell'accumulo aumenta l'autosufficienza ma riduce il valore attuale netto."
                else:
                    j = max(i for i, v in enumerate(dv_) if v > 0)
                    t1 = (f"fino a circa {_it(be_r[j + 1])} kWh i ricavi aggiuntivi compensano il costo dell'accumulo (il VAN "
                          "cresce); oltre, ogni kWh in più aumenta l'autosufficienza ma riduce il valore attuale netto.")
                iv = int(np.argmax([x["VAN"] for x in xs]))
                t2 = ""
                if iv < len(xs) - 1:
                    xa, xb = xs[iv], xs[-1]
                    t2 = (f" Passare da {_it(be_r[iv])} a {_it(be_r[-1])} kWh costa {eur(xb['CAPEX'] - xa['CAPEX'])} in più per "
                          f"{_it((xb['autosufficienza_pct'] - xa['autosufficienza_pct']) * 100, 1)} punti di autosufficienza "
                          f"e riduce il VAN di {eur(xa['VAN'] - xb['VAN'])}.")
                par(f"Come mostra la Tabella {T('bess')}, " + t1 + t2)
        sez = 4

    # ---- 4.4 disposizione e superficie (potenze FV delle configurazioni di dettaglio)
    titolo(f"4.{sez} Disposizione dell'impianto e superficie necessaria", 2)
    kwp_det = list(dict.fromkeys(c["kwp"] for c in (det_c or conf[:1])))
    disp = "in verticale" if str(DISPOSIZIONE_MODULI).strip().lower().startswith("vert") else "in orizzontale"
    nd = len(det_c)
    if nd >= 2 and len(kwp_det) == 1:
        intro = (f"Le {_n_parola(nd)} configurazioni analizzate nel dettaglio ("
                 + _elenco([f"{c['lettera']}, {_cfg(c['kwp'], c['kwh'], True)}" for c in det_c]) + ") hanno lo stesso campo "
                 f"fotovoltaico da {_it(kwp_det[0])} kWp" + (": cambia soltanto la capacità dell'accumulo. " if con_bess else ". "))
    elif nd >= 2:
        intro = ("Le configurazioni analizzate nel dettaglio hanno campi fotovoltaici diversi ("
                 + _elenco([f"{_it(p)} kWp" for p in kwp_det]) + "): per ciascuno sono riportati moduli e superfici. ")
    else:
        intro = f"Il campo fotovoltaico della configurazione analizzata nel dettaglio è da {_it(kwp_det[0])} kWp. "
    for i_p, p in enumerate(kwp_det):
        sup, beta, h_sole = stima_superficie(p, A["lat"])
        figs = {} if in_aderenza() else disegna_campo(sup, beta, h_sole, os.path.join(rel["cartella"], f"campo_{p:g}kWp"))
        suff = f"_{p:g}"
        if in_aderenza():
            testo_s, (int_s, righe_s, larg_s) = superficie_aderenza(sup, p)
            if i_p == 0:
                par(intro + testo_s)
            tabella("moduli" + suff, int_s, righe_s,
                    f"Numero di moduli e superficie occupata al variare della potenza del modulo ({_it(p)} kWp)", larg_s)
            continue
        if i_p == 0:
            par(intro + f"Per l'installazione a terra i moduli sono montati su strutture fisse da {MODULI_IN_ALTEZZA} moduli "
                f"{disp} per {MODULI_PER_STRUTTURA} affiancati ({MODULI_IN_ALTEZZA * MODULI_PER_STRUTTURA} moduli per "
                f"struttura), inclinate di {beta:g}° verso sud e distanziate di {_it(DISTANZA_STRUTTURE_M, 1)} m all'interno "
                "della stessa fila. "
                + (f"Il passo tra le file è di {_it(DISTANZA_FILE_M, 1)} m. " if DISTANZA_FILE_M else
                   "Il passo tra le file è quello che evita l'ombreggiamento reciproco a mezzogiorno del 21 dicembre, quando "
                   f"il sole è più basso ({_it(h_sole, 1)}° sull'orizzonte): passo = L x (cos {beta:g}° + sin {beta:g}° / tan "
                   f"{_it(h_sole, 1)}°), con L lunghezza inclinata della struttura (Figura {F('sezione' + suff)}). ")
                + f"Al terreno occupato dalle file si aggiunge il {_it((FATTORE_AREA_TERRA - 1) * 100)}% per viabilità "
                  "interna, recinzione, cabine e fasce di rispetto.")
        pieni = [x for x in sup.itertuples() if x.numero_moduli % (MODULI_IN_ALTEZZA * MODULI_PER_STRUTTURA)]
        descr = []
        for j, x in enumerate(sup.itertuples()):
            if j == 0:
                descr.append(f"con moduli da {x.potenza_modulo_W} W servono {_it(x.numero_moduli)} moduli, cioè {x.strutture} "
                             f"strutture da {MODULI_IN_ALTEZZA} x {MODULI_PER_STRUTTURA} disposte in {x.file} file da "
                             f"{x.strutture_per_fila} strutture")
            else:
                descr.append(f"con moduli da {x.potenza_modulo_W} W servono {_it(x.numero_moduli)} moduli ({x.strutture} "
                             f"strutture in {x.file} file)")
        nota = ("In tutti i casi l'ultima struttura non è completa. " if len(pieni) == len(sup) else
                (f"Con moduli da {_elenco([str(x.potenza_modulo_W) for x in pieni])} W l'ultima struttura non è completa. "
                 if pieni else ""))
        par(f"La Figura {F('pianta' + suff)} mostra lo schema in pianta del campo da {_it(p)} kWp per le "
            f"{_n_parola(len(sup))} potenze di modulo: " + "; ".join(descr) + ". " + nota
            + f"La Tabella {T('moduli' + suff)} riporta il numero di moduli e la superficie necessaria per ciascuna potenza "
              "di modulo.")
        tabella("moduli" + suff, ["Modulo", "N. moduli", "Potenza installata", "Passo tra le file", "Ingombro del campo",
                                  "Terreno a terra"],
                [[f"{x.potenza_modulo_W} W", _it(x.numero_moduli), f"{_it(x.potenza_installata_kWp, 1)} kWp",
                  f"{_it(x.passo_file_m, 1)} m", f"{_it(x.larghezza_campo_m)} x {_it(x.profondita_campo_m)} m",
                  f"{_it(x.terreno_a_terra_m2)} m² ({_it(x.terreno_a_terra_m2 / 10000, 2)} ha)"] for x in sup.itertuples()],
                f"Numero di moduli e superficie necessaria al variare della potenza del modulo ({_it(p)} kWp)",
                [1.9, 2.0, 2.6, 2.4, 3.4, 4.2])
        figura("sezione" + suff, figs.get("R8_sezione_file"), "Sezione di due file consecutive: con il passo indicato il sole "
               f"del 21 dicembre a mezzogiorno ({_it(h_sole, 1)}°) non proietta ombra sulla fila successiva")
        figura("pianta" + suff, [figs.get(f"R9_pianta_campo_{x.potenza_modulo_W}W") for x in sup.itertuples()],
               f"Schema in pianta del campo fotovoltaico a terra da {_it(p)} kWp per le {_n_parola(len(sup))} potenze di "
               "modulo", 0.62)
    if con_bess:
        caps = _elenco([f"{_it(c['kwh'])} kWh" for c in (det_c or conf[:1]) if c["kwh"] > 0], "o")
        par(f"L'accumulo richiede un'area aggiuntiva da definire in fase di progetto: le dimensioni dipendono dalla capacità "
            f"({caps}) e dal costruttore, e non sono comprese nelle superfici della "
            + _elenco([f"Tabella {T('moduli_' + format(p, 'g'))}" for p in kwp_det]) + ".")

    # ---- 4.5... configurazioni nel dettaglio
    def riferimento(c):
        """Configurazione con cui confrontare c nel testo: quella con il VAN più alto tra le altre a confronto, oppure
        (per quella) quella con il rientro più rapido."""
        altre = [x for x in conf if x is not c]
        if not altre:
            return None
        v = by_ruolo.get("van")
        if v is not None and v is not c:
            return v
        for ru in ("pbp", "capex"):
            if by_ruolo.get(ru) is not None and by_ruolo[ru] is not c:
                return by_ruolo[ru]
        return altre[0]

    for c in det_c:
        sez += 1
        k, fl, bil = c["k"], c["fl"], c["bil"]
        f1 = fl.iloc[0]
        lt, s_ = c["lettera"], f"4.{sez}"
        brevi = [BREVI_RUOLI[r_] for r_ in c["ruoli"] if r_ in BREVI_RUOLI]
        titolo(f"{s_} Configurazione {lt}" + (f" ({', '.join(dict.fromkeys(brevi))})" if brevi else "") + f": "
               f"{_cfg(c['kwp'], c['kwh'], True)}", 2)
        rif = riferimento(c)
        testo = (f"È {_frase_ruolo(c, g, 'autosufficienza', N, vincoli_ok, con_pbp=False)}. " if "manuale" not in c["ruoli"] or len(c["ruoli"]) > 1
                 else "" if singole else "È una configurazione indicata per il confronto. ")
        testo += (f"Investimento {eur(k['CAPEX'])}"
                  + (f" (fotovoltaico {eur(k['CAPEX_FV'])}, accumulo {eur(k['CAPEX_BESS'])} con potenza di {_it(k['BESS_kW'])} kW)"
                     if c["kwh"] > 0 else "")
                  + f", copertura dei consumi {pct(k['autosufficienza_pct'])} in media sui {n_anni} anni, tempo di ritorno "
                  f"{pbx(k['PbP'])} anni, valore attuale netto {eur(k['VAN'])}.")
        if rif is not None:
            r_ = rif["k"]
            dcap, dkwh, dkwp = k["CAPEX"] - r_["CAPEX"], c["kwh"] - rif["kwh"], c["kwp"] - rif["kwp"]
            dvan, dpt = k["VAN"] - r_["VAN"], k["autosufficienza_pct"] - r_["autosufficienza_pct"]
            cosa = (f"{_it(abs(dkwh))} kWh di accumulo {'aggiuntivi' if dkwh > 0 else 'in meno'}" if dkwp == 0 and dkwh != 0 else
                    f"{_it(abs(dkwp))} kWp di fotovoltaico {'in più' if dkwp > 0 else 'in meno'}" if dkwh == 0 and dkwp != 0 else
                    "una diversa combinazione di fotovoltaico e accumulo")
            testo += (f" Rispetto alla configurazione {nome(rif, False)}, "
                      + ("" if singole else f"{_frase_ruolo(rif, g, 'autosufficienza', N, vincoli_ok)}, ") +
                      f"costa {eur(abs(dcap))} "
                      f"{'in più' if dcap >= 0 else 'in meno'} per {cosa}: la copertura "
                      f"{'sale' if dpt >= 0 else 'scende'} al {pct(k['autosufficienza_pct'])}"
                      + (", ma " if (dpt >= 0) != (dvan >= 0) else " e ")
                      + f"il valore attuale netto {'sale' if dvan >= 0 else 'scende'} di {eur(abs(dvan))}.")
        par(testo)

        # 4.x.1 prestazioni
        titolo(f"{s_}.1 Prestazioni energetiche ed economiche", 3)
        med = fl.mean(numeric_only=True)
        cons1 = f1.consumo_kWh
        if dist:
            par(f"La Tabella {T('prest' + lt)} riporta le prestazioni della configurazione nel primo anno di esercizio e in "
                f"media sull'intero periodo. Nel primo anno l'impianto produce {_it(f1.produzione_kWh / 1000, 1)} MWh; "
                f"l'energia condivisa con le utenze è {_it(f1.energia_condivisa_kWh / 1000, 1)} MWh "
                f"({pct(f1.energia_condivisa_kWh / f1.produzione_kWh)} della produzione) e copre il "
                f"{pct(f1.energia_condivisa_kWh / cons1)} dei consumi. "
                + (f"Negli anni la copertura si riduce, fino a una media sui {n_anni} anni del {pct(k['autosufficienza_pct'])}, "
                   "per il degrado dei moduli" + (" e l'invecchiamento dell'accumulo" if c["kwh"] > 0 else "") if
                   k["autosufficienza_pct"] < f1.energia_condivisa_kWh / cons1 - 1e-4 else
                   f"In media sui {n_anni} anni la copertura è del {pct(k['autosufficienza_pct'])}")
                + f"; i consumi presi dalla rete passano da {_it(f1.prelievo_kWh / 1000, 1)} MWh nel primo anno a "
                  f"{_it(fl.prelievo_kWh.iloc[-1] / 1000, 1)} MWh nell'ultimo.")
            righe = [["Produzione", f"{_it(f1.produzione_kWh / 1000, 1)} MWh", f"{_it(med.produzione_kWh / 1000, 1)} MWh"],
                     ["Energia condivisa", f"{_it(f1.energia_condivisa_kWh / 1000, 1)} MWh", f"{_it(med.energia_condivisa_kWh / 1000, 1)} MWh"],
                     ["  di cui con premio al produttore", f"{_it(f1.condivisa_premio_produttore_kWh / 1000, 1)} MWh",
                      f"{_it(med.condivisa_premio_produttore_kWh / 1000, 1)} MWh"],
                     ["  di cui con premio per finalità sociali", f"{_it(f1.condivisa_premio_sociale_kWh / 1000, 1)} MWh",
                      f"{_it(med.condivisa_premio_sociale_kWh / 1000, 1)} MWh"],
                     ["Copertura dei consumi", pct(f1.energia_condivisa_kWh / cons1), pct(k["autosufficienza_pct"])]]
        else:
            par(f"La Tabella {T('prest' + lt)} riporta le prestazioni della configurazione nel primo anno di esercizio e in "
                f"media sull'intero periodo. Nel primo anno l'impianto produce {_it(f1.produzione_kWh / 1000, 1)} MWh, di cui "
                f"{_it(f1.autoconsumo_totale_kWh / 1000, 1)} MWh consumati in sito, e copre il "
                f"{pct(f1.autoconsumo_totale_kWh / cons1)} dei consumi; in media sui {n_anni} anni l'autosufficienza è del "
                f"{pct(k['autosufficienza_pct'])}.")
            righe = [["Produzione", f"{_it(f1.produzione_kWh / 1000, 1)} MWh", f"{_it(med.produzione_kWh / 1000, 1)} MWh"],
                     ["Autoconsumo diretto", f"{_it(f1.autoconsumo_diretto_kWh / 1000, 1)} MWh", f"{_it(med.autoconsumo_diretto_kWh / 1000, 1)} MWh"]]
            if c["kwh"] > 0:
                righe.append(["Autoconsumo tramite accumulo", f"{_it(f1.autoconsumo_bess_kWh / 1000, 1)} MWh",
                              f"{_it(med.autoconsumo_bess_kWh / 1000, 1)} MWh"])
            righe += [["Energia immessa in rete", f"{_it(f1.immissione_kWh / 1000, 1)} MWh", f"{_it(med.immissione_kWh / 1000, 1)} MWh"],
                      ["Energia prelevata dalla rete", f"{_it(f1.prelievo_kWh / 1000, 1)} MWh", f"{_it(med.prelievo_kWh / 1000, 1)} MWh"],
                      ["Autosufficienza", pct(f1.autoconsumo_totale_kWh / cons1), pct(k["autosufficienza_pct"])]]
        if c["kwh"] > 0 and "cicli_equivalenti" in fl:
            righe.append(["Cicli equivalenti dell'accumulo", f"{_it(f1.cicli_equivalenti)} all'anno",
                          f"{_it(med.cicli_equivalenti)} all'anno"])
        if dist:
            righe += [["Ricavi dalla vendita dell'energia", eur(f1.ricavi_immissione_EUR), eur(med.ricavi_immissione_EUR)],
                      ["Premio al produttore", eur(f1.incentivo_autoconsumo_EUR), eur(med.incentivo_autoconsumo_EUR)],
                      ["Premio per finalità sociali", eur(f1.premio_sociale_EUR),
                       f"{eur(med.premio_sociale_EUR)} (totale {eur(fl.premio_sociale_EUR.sum())})"]]
        else:
            righe += [["Minore spesa per l'energia acquistata", eur(f1.risparmio_bolletta_EUR), eur(med.risparmio_bolletta_EUR)],
                      ["Ricavi dalla vendita dell'energia", eur(f1.ricavi_immissione_EUR), eur(med.ricavi_immissione_EUR)]]
            if INCENTIVO_AUTOCONSUMO_EUR_KWH:
                righe.append(["Incentivo sull'energia autoconsumata", eur(f1.incentivo_autoconsumo_EUR), eur(med.incentivo_autoconsumo_EUR)])
        if fl.scarica_arbitraggio_kWh.sum() > 0:
            righe += [["Energia acquistata per l'arbitraggio", f"{_it(f1.carica_rete_arbitraggio_kWh / 1000, 1)} MWh",
                       f"{_it(med.carica_rete_arbitraggio_kWh / 1000, 1)} MWh"],
                      ["Margine netto dell'arbitraggio", eur(f1.arbitraggio_EUR), eur(med.arbitraggio_EUR)]]
        righe.append(["Costi di esercizio", eur(-f1.opex_EUR), eur(-med.opex_EUR)])
        so = -(fl.sost_inverter_EUR + fl.sost_bess_EUR)
        if so.sum() > 0:
            righe.append(["Sostituzioni (inverter, accumulo)", eur(so.iloc[0]), f"{eur(so.mean())} (totale {eur(so.sum())})"])
        righe.append(["Flusso di cassa", eur(f1.flusso_EUR), eur(med.flusso_EUR)])
        tabella("prest" + lt, ["Grandezza", f"Primo anno ({ANNO_INIZIO})", f"Media {n_anni} anni"], righe,
                f"Prestazioni energetiche ed economiche della configurazione {_cfg(c['kwp'], c['kwh'], True)}", [7.2, 4.2, 5.2])

        # 4.x.2 funzionamento nell'anno
        titolo(f"{s_}.2 Funzionamento nel corso dell'anno", 3)
        mesi = bil[bil.mese != "TOTALE"].reset_index(drop=True)
        sopra = [MESI_IT[int(m[5:7]) - 1] for m, pr, co in zip(mesi.mese, mesi.produzione_kWh, mesi.consumo_kWh) if pr > co]
        cop_m = mesi["autosufficienza %"]
        lo_, hi_ = cop_m.min(), cop_m.max()
        m_lo = _elenco_mesi([m for m, v in zip(mesi.mese, cop_m) if abs(v - lo_) < 5e-4])
        m_hi = _elenco_mesi([m for m, v in zip(mesi.mese, cop_m) if abs(v - hi_) < 5e-4])
        sotto_ = [MESI_IT[int(m[5:7]) - 1] for m, pr, co in zip(mesi.mese, mesi.produzione_kWh, mesi.consumo_kWh) if pr <= co]
        par(f"La Figura {F('mensile' + lt)} confronta mese per mese i consumi del cliente, la produzione del fotovoltaico"
            + (" e l'energia fornita dalla batteria" if c["kwh"] > 0 else "") + " nel primo anno simulato. "
            + ((f"La produzione supera i consumi {'nei mesi' if len(sopra) > 1 else 'nel mese'} di {_elenco(sopra)}; negli altri mesi i consumi sono più alti e la "
                "quota coperta dal solo fotovoltaico scende. " if len(sopra) <= 6 else
                f"La produzione supera i consumi in tutti i mesi tranne {_elenco(sotto_)}, quando i consumi sono più alti e "
                "la quota coperta dal solo fotovoltaico scende. ") if 0 < len(sopra) < 12 else
               ("La produzione supera i consumi in tutti i mesi. " if sopra else "I consumi superano la produzione in tutti i mesi. "))
            + f"La copertura dei consumi" + (" con energia condivisa" if dist else "") + f" va dal {pct(lo_)} di "
            f"{m_lo} al {pct(hi_)} di {m_hi}; la Tabella {T('mesi' + lt)} riporta il bilancio mese per mese.")
        figura("mensile" + lt, c["fig"].get("R1_consumi_e_produzione_mensili"), "Consumi del cliente, produzione del "
               "fotovoltaico" + (" ed energia fornita dalla batteria" if c["kwh"] > 0 else "") + ", mese per mese (primo anno "
               "simulato)", 0.9)
        arb_c = fl.scarica_arbitraggio_kWh.sum() > 0
        if dist:
            tabella("mesi" + lt, ["Mese", "Consumo", "Produzione", "Energia condivisa", "Immessa non condivisa"]
                    + (["Coperti da arbitraggio"] if arb_c else []) + ["Consumi non coperti", "Copertura"],
                    [["TOTALE" if m.mese == "TOTALE" else _mese(m.mese, breve=True), _it(m.consumo_kWh / 1000, 1),
                      _it(m.produzione_kWh / 1000, 1), _it(m.energia_condivisa_kWh / 1000, 1), _it(m.immissione_kWh / 1000, 1)]
                     + ([_it(m.arbitraggio_kWh / 1000, 1)] if arb_c else [])
                     + [_it(0.0 if abs(m.prelievo_kWh) < 50 else m.prelievo_kWh / 1000, 1),
                        pct(m["autosufficienza %"])] for _, m in bil.iterrows()],
                    f"Bilancio mensile [MWh] della configurazione {_cfg(c['kwp'], c['kwh'], True)} nel primo anno simulato "
                    f"({ANNO_INIZIO})", [2.1, 1.9, 2.1, 2.3, 2.3, 2.1, 2.1, 1.8] if arb_c else [2.4, 2.2, 2.4, 2.6, 2.6, 2.4, 2.0])
        else:
            tabella("mesi" + lt, ["Mese", "Consumo", "Produz.", "Autocons. diretto", "Da accumulo"] + (["Arbitr."] if arb_c else [])
                    + ["Prelievo", "Immissione", "Autosuff."],
                    [["TOTALE" if m.mese == "TOTALE" else _mese(m.mese, breve=True), _it(m.consumo_kWh / 1000, 1),
                      _it(m.produzione_kWh / 1000, 1), _it(m.autoconsumo_diretto_kWh / 1000, 1),
                      _it(m.autoconsumo_bess_kWh / 1000, 1)] + ([_it(m.arbitraggio_kWh / 1000, 1)] if arb_c else [])
                     + [_it(m.prelievo_kWh / 1000, 1), _it(m.immissione_kWh / 1000, 1), pct(m["autosufficienza %"])]
                     for _, m in bil.iterrows()],
                    f"Bilancio mensile [MWh] della configurazione {_cfg(c['kwp'], c['kwh'], True)} nel primo anno simulato "
                    f"({ANNO_INIZIO})")
        i_min, i_max = mesi.produzione_kWh.idxmin(), mesi.produzione_kWh.idxmax()
        mm = lambda i: MESI_IT[int(mesi.mese[i][5:7]) - 1]
        ordine = sorted([i_min, i_max], key=lambda i: mesi.mese[i])
        par(f"La Figura {F('giornata' + lt)} mostra la giornata media di ogni mese: i consumi (linea blu) sono coperti dal "
            "fotovoltaico (giallo)" + (", dalla scarica dell'accumulo (verde)" if c["kwh"] > 0 else "") + " e dalla rete "
            "(grigio); la produzione del fotovoltaico è la linea arancione e l'energia eccedente, venduta alla rete, è sotto "
            f"lo zero. La Figura {F('tipica' + lt)} ne mette a confronto due: il mese con meno sole ({mm(i_min)}) e quello con "
            f"più sole ({mm(i_max)}). In {mm(i_min)} la copertura dei consumi è del {pct(mesi['autosufficienza %'][i_min])}"
            f" e la produzione eccedente venduta alla rete è di {_it(mesi.immissione_kWh[i_min] / 1000, 1)} MWh; in "
            f"{mm(i_max)} il fotovoltaico copre i consumi nelle ore centrali"
            + (", l'eccedenza carica la batteria, che la restituisce nelle ore serali, mentre di notte i consumi sono coperti "
               "dalla rete" if c["kwh"] > 0 else " e di notte i consumi sono coperti dalla rete")
            + f" (copertura del mese {pct(mesi['autosufficienza %'][i_max])}).")
        figura("giornata" + lt, c["fig"].get("01"), "Giornata media di ogni mese: consumi (linea blu) coperti dal "
               "fotovoltaico (giallo)" + (", dalla scarica dell'accumulo (verde)" if c["kwh"] > 0 else "") + " e dalla rete "
               "(grigio); produzione FV in arancione; energia venduta alla rete sotto lo zero")
        figura("tipica" + lt, c["fig"].get("R4_giornata_tipica"), "Una giornata tipica nel mese con meno sole e in quello "
               "con più sole: i consumi sono coperti dal fotovoltaico (giallo)" + (", dalla batteria (verde)" if c["kwh"] > 0 else "")
               + " e dalla rete (grigio); l'energia eccedente è sotto lo zero (azzurro)")

        # 4.x.3 origine e destinazione
        titolo(f"{s_}.3 Origine dei consumi e destinazione dell'energia prodotta", 3)
        q = quote_energia(fl, bil, True)
        vis = lambda v: v >= 0.0005
        if dist:
            cond = q["prodotta"][0] + q["prodotta"][1]
            par(f"La Figura {F('anelli' + lt)} riassume i {n_anni} anni. A sinistra, i consumi del cliente: il "
                f"{pct(q['consumi'][0])} è coperto con energia condivisa"
                + (f", il {pct(q['consumi'][1])} dall'accumulo con energia acquistata (arbitraggio)" if vis(q['consumi'][1]) else "")
                + f"; il resto, {pct(q['consumi'][2])}, resta a carico della rete. A destra, l'energia prodotta, tutta immessa "
                  f"in rete: il {pct(cond)} è condivisa e riceve il premio"
                + (f" (di cui il {pct(q['prodotta'][1])} con premio destinato a finalità sociali)" if vis(q['prodotta'][1]) else "")
                + f", il {pct(q['prodotta'][2])} è immessa e non condivisa, cioè venduta al solo prezzo di mercato, e il "
                  f"{pct(q['prodotta'][3])} è perso nei rendimenti di batteria e conversioni.")
            didasc = (f"Configurazione {_cfg(c['kwp'], c['kwh'], True)}: consumi coperti con energia condivisa (a sinistra) e "
                      f"destinazione dell'energia prodotta (a destra) nei {n_anni} anni simulati")
        else:
            par(f"La Figura {F('anelli' + lt)} riassume i {n_anni} anni. A sinistra, i consumi del cliente: il "
                f"{pct(q['consumi'][0])} è coperto subito dal fotovoltaico"
                + (f", il {pct(q['consumi'][1])} dalla batteria" if vis(q['consumi'][1]) else "")
                + (f", il {pct(q['consumi'][2])} dalla batteria con energia acquistata" if vis(q['consumi'][2]) else "")
                + f" e il {pct(q['consumi'][3])} è preso dalla rete. A destra, l'energia prodotta: il {pct(q['prodotta'][0])} "
                  "è consumata subito"
                + (f", il {pct(q['prodotta'][1])} in seguito tramite la batteria" if vis(q['prodotta'][1]) else "")
                + f", il {pct(q['prodotta'][2])} è venduta alla rete e il {pct(q['prodotta'][3])} è perso nei rendimenti di "
                  "batteria e conversioni.")
            didasc = (f"Configurazione {_cfg(c['kwp'], c['kwh'], True)}: origine dei consumi (a sinistra) e destinazione "
                      f"dell'energia prodotta (a destra) nei {n_anni} anni simulati")
        figura("anelli" + lt, c["fig"].get("R2_origine_e_destinazione_energia"), didasc, 0.95)

        # 4.x.4 flusso di cassa
        titolo(f"{s_}.4 Flusso di cassa e rientro dell'investimento", 3)
        par("Il flusso di cassa annuo è la somma " + ("dei ricavi dalla vendita dell'energia e del premio sull'energia "
                                                       "condivisa che resta al produttore" if dist else
                                                       "della minore spesa per l'energia acquistata e dei ricavi dalla "
                                                       "vendita dell'energia immessa")
            + ", al netto dei costi di esercizio" + (" e delle sostituzioni" if so.sum() > 0 else "") + ". "
            f"Nel primo anno vale {eur(f1.flusso_EUR)}. La Figura {F('cassa' + lt)} mostra come l'investimento di "
            f"{eur(k['CAPEX'])} rientra negli anni: la linea continua è il guadagno cumulato, quella tratteggiata tiene conto "
            f"del valore del denaro nel tempo (tasso del {_num(TASSO_ATTUALIZZAZIONE * 100, 0, 2)}%). "
            + (f"Il tempo di ritorno semplice è di {pbx(k['PbP'])} anni, quello attualizzato di {pb(k['PbP_attualizzato'])} anni. "
               if not np.isnan(k["PbP"]) else f"L'investimento non rientra entro i {n_anni} anni. ")
            + f"A fine periodo il guadagno cumulato, senza attualizzazione, è di {eur(fl.cumulato_EUR.iloc[-1])}; con "
              f"l'attualizzazione, che dà il valore attuale netto, è di {eur(k['VAN'])}. La Tabella {T('cassa' + lt)} riporta "
              "i valori anno per anno.")
        figura("cassa" + lt, c["fig"].get("R6_rientro_investimento"), "Andamento negli anni del flusso di cassa cumulato, al "
               "netto dell'investimento: l'investimento è rientrato quando la linea supera lo zero", 0.85)
        con_s = so.sum() > 0
        if dist:
            intest = ["Anno", "Produzione [MWh]", "Energia condivisa [MWh]", "Consumi coperti", "Ricavi vendita [€]",
                      "Premio produttore [€]", "Costi di esercizio [€]"]
            riga = lambda q_: [_it(q_.produzione_kWh / 1000, 1), _it(q_.energia_condivisa_kWh / 1000, 1),
                               pct(q_.autosufficienza_pct), _it(q_.ricavi_immissione_EUR), _it(q_.incentivo_autoconsumo_EUR),
                               _it(q_.opex_EUR)]
            tot_ = [_it(fl.produzione_kWh.sum() / 1000, 1), _it(fl.energia_condivisa_kWh.sum() / 1000, 1),
                    pct(fl.energia_condivisa_kWh.sum() / fl.consumo_kWh.sum()), _it(fl.ricavi_immissione_EUR.sum()),
                    _it(fl.incentivo_autoconsumo_EUR.sum()), _it(fl.opex_EUR.sum())]
        else:
            intest = ["Anno", "Produzione [MWh]", "Autoconsumo [MWh]", "Autosuff.", "Minore spesa [€]", "Ricavi vendita [€]",
                      "Costi di esercizio [€]"]
            riga = lambda q_: [_it(q_.produzione_kWh / 1000, 1), _it(q_.autoconsumo_totale_kWh / 1000, 1),
                               pct(q_.autosufficienza_pct), _it(q_.risparmio_bolletta_EUR + q_.incentivo_autoconsumo_EUR),
                               _it(q_.ricavi_immissione_EUR), _it(q_.opex_EUR)]
            tot_ = [_it(fl.produzione_kWh.sum() / 1000, 1), _it(fl.autoconsumo_totale_kWh.sum() / 1000, 1),
                    pct(fl.autoconsumo_totale_kWh.sum() / fl.consumo_kWh.sum()),
                    _it((fl.risparmio_bolletta_EUR + fl.incentivo_autoconsumo_EUR).sum()), _it(fl.ricavi_immissione_EUR.sum()),
                    _it(fl.opex_EUR.sum())]
        if con_s:
            intest.append("Sostituzioni [€]")
        intest += ["Flusso di cassa [€]", "Cumulato [€]"]
        righe = []
        for _, q_ in fl.iterrows():
            righe.append([str(int(q_.anno))] + riga(q_) + ([_it(q_.sost_inverter_EUR + q_.sost_bess_EUR)] if con_s else [])
                         + [_it(q_.flusso_EUR), _it(q_.cumulato_EUR)])
        righe.append(["Totale"] + tot_ + ([_it(-so.sum())] if con_s else []) + [_it(fl.flusso_EUR.sum()), ""])
        tabella("cassa" + lt, intest, righe, f"Flusso di cassa anno per anno della configurazione "
                f"{_cfg(c['kwp'], c['kwh'], True)} (investimento iniziale di {eur(k['CAPEX'])} nel cumulato)",
                [1.3, 1.9, 2.0, 1.7, 1.9, 1.9, 1.7, 2.0, 2.0] if not con_s else [1.2, 1.7, 1.8, 1.5, 1.7, 1.7, 1.6, 1.6, 1.8, 1.8])

        # 4.x.5 premio sociale (solo autoconsumo a distanza)
        n_sub = 5
        if dist:
            titolo(f"{s_}.5 Valorizzazione dell'energia e premio per finalità sociali", 3)
            n_sub = 6
            ps = fl.premio_sociale_EUR
            n_con = int((ps > 0.5).sum())
            testo = (f"Quando l'energia condivisa supera il {pct(QUOTA_PREMIO_PRODUTTORE, 0)} dell'energia immessa, il premio "
                     "sull'eccedenza è erogato ma deve essere destinato a finalità sociali: non entra nel valore attuale netto "
                     "né nel tempo di ritorno. ")
            if n_con == 0:
                par(testo + "In questa configurazione non accade in nessun anno: tutto il premio resta al produttore.")
            else:
                minimo = ps.sum() < 0.01 * fl.incentivo_autoconsumo_EUR.sum()
                if n_con == len(fl):
                    testo += (f"In questa configurazione accade in tutti gli anni: la Tabella {T('sociale' + lt)} riporta "
                              f"l'energia condivisa oltre la soglia e il premio corrispondente, pari a {eur(ps.iloc[0])} nel "
                              f"primo anno e a {eur(ps.sum())} nei {n_anni} anni (in media {eur(ps.mean())} all'anno).")
                else:
                    testo += (f"In questa configurazione accade "
                              + ("solo in pochi anni" if n_con <= len(fl) / 4 else f"in {n_con} anni su {len(fl)}")
                              + (", e per quantità minime" if minimo else "")
                              + f": la Tabella {T('sociale' + lt)} riporta l'energia condivisa oltre la soglia e il premio "
                                f"corrispondente, pari a {eur(ps.sum())} nei {n_anni} anni.")
                par(testo)
                cum = ps.cumsum()
                tabella("sociale" + lt, ["Anno", "Energia condivisa [MWh]", "di cui oltre la soglia [MWh]", "Premio sociale [€]",
                                         "Cumulato [€]"],
                        [[str(int(a)), _it(e / 1000, 1), _it(s / 1000, 1), _it(p), _it(cc)] for a, e, s, p, cc in
                         zip(fl.anno, fl.energia_condivisa_kWh, fl.condivisa_premio_sociale_kWh, ps, cum)]
                        + [["TOTALE", _it(fl.energia_condivisa_kWh.sum() / 1000, 1),
                            _it(fl.condivisa_premio_sociale_kWh.sum() / 1000, 1), _it(ps.sum()), ""]],
                        f"Premio destinato a finalità sociali anno per anno ({_cfg(c['kwp'], c['kwh'], True)}), escluso dai "
                        "flussi di cassa", [2.4, 3.6, 3.8, 3.4, 3.4])

        # 4.x.6 CO2
        titolo(f"{s_}.{n_sub} Emissioni di CO2 evitate", 3)
        co = emissioni_co2(fl)
        par(f"Le emissioni sono calcolate con il fattore di emissione dei consumi elettrici nazionali "
            f"({_it(FATTORE_EMISSIONE_KGCO2_KWH * 1000, 1)} g CO2/kWh, ISPRA). Senza impianto tutti i consumi sono coperti "
            "dalla rete; con l'impianto resta a carico della rete solo la parte dei consumi non coperta"
            + (" dall'energia condivisa" if dist else " dall'impianto") + f". Come mostra la Tabella {T('co2' + lt)}, la CO2 "
            f"equivalente evitata è di {_it(co.evitata_t.iloc[0], 1)} t nel primo anno e di {_it(co.evitata_t.sum())} t nei "
            f"{n_anni} anni.")
        tabella("co2" + lt, ["Emissioni di CO2 equivalente", "Primo anno", f"Totale {n_anni} anni"],
                [["Senza impianto", f"{_it(co.senza_impianto_t.iloc[0], 1)} t", f"{_it(co.senza_impianto_t.sum())} t"],
                 ["Con impianto", f"{_it(co.con_impianto_t.iloc[0], 1)} t", f"{_it(co.con_impianto_t.sum())} t"],
                 ["CO2 equivalente evitata", f"{_it(co.evitata_t.iloc[0], 1)} t", f"{_it(co.evitata_t.sum())} t"]],
                f"Emissioni di CO2 equivalente ({_cfg(c['kwp'], c['kwh'], True)})", [7.2, 4.4, 4.4])

    # ---- confronto finale
    if n_c >= 2:
        sez += 1
        lett = _elenco([c["lettera"] for c in conf])
        titolo(f"4.{sez} Confronto finale tra le configurazioni {lett}", 2)
        from collections import Counter
        p_r = Counter(c["kwp"] for c in conf).most_common(1)[0][0]
        grp = sorted([c for c in conf if c["kwp"] == p_r], key=lambda c: c["kwh"])
        rip = {c["lettera"]: ripartizione_consumi(c["k"]) for c in conf}
        testo = (f"La Tabella {T('finale')} riporta i risultati delle {_n_parola(n_c)} configurazioni a confronto (valori medi "
                 f"sui {n_anni} anni, salvo dove è indicato il primo anno). La Figura {F('origine')} mostra da dove arriva "
                 "l'energia consumata")
        if con_bess and len(grp) >= 2 and grp[-1]["kwh"] > grp[0]["kwh"]:
            dir_ = [rip[c["lettera"]][0] for c in grp]
            testo += (f": il fotovoltaico fornisce direttamente circa {_it(np.mean(dir_))} MWh all'anno in tutte le "
                      f"configurazioni da {_it(p_r)} kWp; aumentando la batteria cresce l'energia fornita dall'accumulo, "
                      + _elenco([f"{'da' if i == 0 else 'a'} {_it(rip[c['lettera']][1])} MWh in {c['lettera']}"
                                 for i, c in enumerate(grp)])
                      + ", e scende quella prelevata dalla rete, "
                      + _elenco([f"{'da' if i == 0 else 'a'} {_it(c['k']['prelievo_MWh'])}" for i, c in enumerate(grp)])
                      + " MWh all'anno.")
            for c in conf:
                if c["kwp"] != p_r:
                    rifc = by_ruolo.get("van") if by_ruolo.get("van") in grp else grp[0]
                    d_p = (c["kwp"] - p_r) / p_r
                    testo += (f" La configurazione {c['lettera']} ({_cfg(c['kwp'], c['kwh'], True)}) ha un fotovoltaico "
                              f"{'leggermente ' if abs(d_p) <= 0.05 else ''}{'più piccolo' if d_p < 0 else 'più grande'}"
                              + (f" e una batteria {'più grande' if c['kwh'] > rifc['kwh'] else 'più piccola'} di {rifc['lettera']}."
                                 if c["kwh"] != rifc["kwh"] else f" di {rifc['lettera']}."))
        else:
            testo += "."
        par(testo)
        rr = lambda lab, f: [lab] + [f(c) for c in conf]
        co2 = {c["lettera"]: emissioni_co2(c["fl"]).evitata_t.sum() for c in conf}
        cons = lambda x: x["autocons_totale_MWh"] + x["prelievo_MWh"] + x.get("arbitraggio_MWh", 0.0)
        righe = [rr("Potenza fotovoltaica [kWp]", lambda c: _it(c["kwp"]))]
        if con_bess:
            righe.append(rr("Capacità dell'accumulo [kWh]", lambda c: _it(c["kwh"])))
        righe.append(rr("Investimento totale [€]", lambda c: _it(c["k"]["CAPEX"])))
        if con_bess:
            righe.append(rr("  di cui accumulo [€]", lambda c: _it(c["k"]["CAPEX_BESS"])))
        righe += [rr("Produzione [MWh/anno]", lambda c: _it(c["k"]["produzione_MWh"], 1))]
        if dist:
            righe += [rr("Energia condivisa [MWh/anno]", lambda c: _it(c["k"]["energia_condivisa_MWh"], 1)),
                      rr("  in % della produzione", lambda c: pct(c["k"]["autoconsumo_pct"])),
                      rr("Consumi coperti con energia condivisa", lambda c: pct(c["k"]["autosufficienza_pct"]))]
        else:
            righe += [rr("Autoconsumo [MWh/anno]", lambda c: _it(c["k"]["autocons_totale_MWh"], 1)),
                      rr("  in % della produzione", lambda c: pct(c["k"]["autoconsumo_pct"])),
                      rr("Autosufficienza", lambda c: pct(c["k"]["autosufficienza_pct"]))]
        if con_bess:
            righe += [rr("  di cui direttamente dal fotovoltaico", lambda c: pct(rip[c["lettera"]][0] / cons(c["k"]))),
                      rr("  di cui dalla batteria", lambda c: pct(rip[c["lettera"]][1] / cons(c["k"])))]
        righe += [rr("Consumi presi dalla rete [MWh/anno]", lambda c: _it(c["k"]["prelievo_MWh"], 1)),
                  rr(("Energia immessa non condivisa" if dist else "Energia immessa in rete") + " [MWh/anno]",
                     lambda c: _it(c["k"]["immissione_MWh"], 1))]
        if con_bess:
            righe.append(rr("Cicli equivalenti della batteria [all'anno]", lambda c: _it(c["k"]["cicli_eq_anno"])))
        righe += [rr("Ricavi dalla vendita dell'energia, 1° anno [€]", lambda c: _it(c["k"]["ricavi_anno1"]))]
        if dist:
            righe.append(rr("Premio al produttore, 1° anno [€]", lambda c: _it(c["k"]["incentivo_anno1"])))
        else:
            righe.append(rr("Minore spesa per l'energia, 1° anno [€]", lambda c: _it(c["k"]["risparmio_anno1"])))
        righe += [rr("Flusso di cassa, 1° anno [€]", lambda c: _it(c["k"]["beneficio_anno1"])),
                  rr("Tempo di ritorno semplice [anni]", lambda c: pb(c["k"]["PbP"], 2)),
                  rr("Tempo di ritorno attualizzato [anni]", lambda c: pb(c["k"]["PbP_attualizzato"])),
                  rr(f"Valore attuale netto a {n_anni} anni [€]", lambda c: _it(c["k"]["VAN"]))]
        if dist:
            righe.append(rr(f"Premio per finalità sociali, {n_anni} anni [€]", lambda c: _it(c["k"]["premio_sociale_totale_EUR"])))
        righe.append(rr(f"CO2 evitata in {n_anni} anni [t]", lambda c: _it(co2[c["lettera"]])))
        lc = max(2.2, min(2.8, 10.4 / n_c))
        tabella("finale", ["Grandezza"] + [f"{c['lettera']}  {_cfg(c['kwp'], c['kwh'])}" for c in conf], righe,
                f"Confronto tra le configurazioni {lett} (medie su {n_anni} anni, salvo dove indicato il 1° anno)",
                [16.6 - lc * n_c] + [lc] * n_c)
        figura("origine", FG.get("G6_origine_consumi"), f"Origine dell'energia consumata dal cliente nelle configurazioni "
               f"{lett} (media annua sui {n_anni} anni)", 0.85)
        x1, x2 = (det_c[0], det_c[-1]) if len(det_c) >= 2 else (conf[0], conf[-1])
        if x1 is not x2:
            a1_, a2_ = x1["k"], x2["k"]
            if x1["kwp"] == x2["kwp"] and con_bess:
                cioe = f"cioè da {_it(x1['kwh'])} a {_it(x2['kwh'])} kWh di accumulo"
            else:
                cioe = f"cioè da {_cfg(x1['kwp'], x1['kwh'], True)} a {_cfg(x2['kwp'], x2['kwh'], True)}"
            dpt = (a2_["autosufficienza_pct"] - a1_["autosufficienza_pct"]) * 100
            drete = a1_["prelievo_MWh"] - a2_["prelievo_MWh"]
            dco = co2[x2["lettera"]] - co2[x1["lettera"]]
            dcap = a2_["CAPEX"] - a1_["CAPEX"]
            par(f"Ad esempio, passare da {x1['lettera']} a {x2['lettera']}, {cioe}, "
                f"{'aumenta' if dpt >= 0 else 'riduce'} la copertura dei consumi di {_it(abs(dpt), 1)} punti percentuali, "
                f"{'riduce' if drete >= 0 else 'aumenta'} l'energia presa dalla rete di {_it(abs(drete))} MWh all'anno e "
                f"{'riduce' if dco >= 0 else 'aumenta'} le emissioni di CO2 di {_it(abs(dco))} t in {n_anni} anni, "
                + (f"ma richiede {eur(dcap)} di investimento in più." if dcap >= 0 else
                   f"con {eur(-dcap)} di investimento in meno."))

    # ===================================================================== 5. CONCLUSIONI
    titolo("5. Conclusioni")
    cresc = (f", aumentati del {_num(AUMENTO_CONSUMI * 100, 0, 1)}%" if modo == "costante" and AUMENTO_CONSUMI else
             f", con {descrizione_crescita().replace('consumi del cliente ', '')}" if modo not in ("costante", "nessuna") else "")
    par(f"Sulla base della simulazione quartoraria su {n_anni} anni ({anni_txt}) dei consumi misurati {periodo}{cresc}, "
        + (("le configurazioni analizzate danno i risultati seguenti." if n_c > 1 else
            "la configurazione analizzata dà il risultato seguente.") if singole else
           "si propongono le configurazioni seguenti, ciascuna valida a seconda dell'obiettivo che si vuole privilegiare."
           if n_c > 1 else "si propone la configurazione seguente."))
    for c in conf:
        k = c["k"]
        tit = TITOLI_RUOLI.get(c["ruoli"][0], f"Ottimo '{c['ruoli'][0]}'")
        if len(c["ruoli"]) > 1 and c["ruoli"][1] in TITOLI_RUOLI and TITOLI_RUOLI[c["ruoli"][1]] != tit:
            tit += " e " + TITOLI_RUOLI[c["ruoli"][1]][0].lower() + TITOLI_RUOLI[c["ruoli"][1]][1:]
        if singole:
            tit = f"Configurazione {c['lettera']}" if n_c > 1 else "Configurazione"
        testo = ((" " if singole else f" È la configurazione {c['lettera']}, ") + f"{_cfg(c['kwp'], c['kwh'], True)}: investimento {eur(k['CAPEX'])}, "
                 f"autosufficienza {pct(k['autosufficienza_pct'])}, ritorno {pbx(k['PbP'])} anni, VAN {eur(k['VAN'])}"
                 + (", il più alto" if "van" in c["ruoli"] else "") + ".")
        rif = riferimento(c)
        if rif is not None and k["CAPEX"] > rif["k"]["CAPEX"]:      # confronto con una configurazione più economica
            r_ = rif["k"]
            dcap, dpt, dvan = k["CAPEX"] - r_["CAPEX"], (k["autosufficienza_pct"] - r_["autosufficienza_pct"]) * 100, k["VAN"] - r_["VAN"]
            fuori = not (k["PbP"] <= PBP_MAX_ANNI) and not singole
            testo += (f" Rispetto alla {rif['lettera']} richiede {eur(abs(dcap))} {'in più' if dcap >= 0 else 'in meno'}, copre "
                      f"{_it(abs(dpt), 1)} punti percentuali di consumi {'in più' if dpt >= 0 else 'in meno'} e ha un VAN "
                      f"{'superiore' if dvan >= 0 else 'inferiore'} di circa {eur(round(abs(dvan), -3))}"
                      + (f", con un tempo di ritorno oltre il limite di {N} anni." if fuori else
                         (f", con un ritorno ancora entro i {N} anni." if dcap > 0 and not singole else ".")))
        punto(testo, prefisso=tit + ".")

    # ---- numeri delle figure e delle tabelle nei rimandi
    mancanti = set()

    def num_rif(m):
        v = etichette.get(m.group(1))
        if v is None:
            mancanti.add(m.group(1))
            return "?"
        return str(v)
    blocchi = [(b[0], re.sub(r"«([FT]:[^»]+)»", num_rif, b[1]), *b[2:]) if b[0] in ("p", "li") else b for b in blocchi]
    if mancanti:
        print(f"   ! Relazione: rimandi senza figura o tabella: {sorted(mancanti)}")
    _scrivi_docx(blocchi, path)
    print(f"   Relazione: {path}")


# #####################################################################################
#  12 ter. RELAZIONE PER CONFIGURAZIONI (TIPO_RELAZIONE = 'configurazioni')
# #####################################################################################
# Relazione per il committente quando le configurazioni sono già state scelte (RELAZIONE_CONFRONTO, 1-8 voci, numerate
# 1, 2, 3...): nessuna presentazione degli ottimi, un capitolo per configurazione e molta attenzione ai flussi di cassa.
#   1. Obiettivo (configurazioni, consumi usati, flussi e bolletta, definizione di copertura, iperammortamento)
#   2. Dati di ingresso: sito e autoconsumo a distanza, consumi, producibilità (G1), prezzi
#   3. Metodi: calcolo dell'energia, flussi di cassa e bollette (voci, inflazione, differenza), indicatori
#   4... un capitolo per configurazione, su pagina nuova: sintesi, energia nell'anno (R1, bilancio mensile, giornata
#        media 01, giornate tipiche R4, R2), flussi e bolletta del primo anno mese per mese, flussi e bolletta anno per
#        anno con media (R11, R6), superficie (tabella, sezione R8, piante R9 affiancate a due a due)
#   N. confronto tra le configurazioni (tabella, G4) e conclusioni
#   N+1. iperammortamento (IPERAMMORTAMENTO = True): misura, requisiti dell'art. 8 del decreto attuativo, verifica del
#        limite del 105%, sezione agevolata e beneficio fiscale per ogni configurazione, limiti e verifiche
# BOLLETTA: in autoconsumo a distanza il committente paga la stessa bolletta con o senza impianto, quindi la bolletta
# non entra in VAN e payback; la relazione la affianca ai flussi: bolletta = consumi x prezzo di acquisto quarto d'ora
# per quarto d'ora (costo_energia_senza_impianto_EUR), differenza = flusso dell'impianto - bolletta. Con
# MUTUI il paragrafo .4 unisce flussi, rate e bolletta (una tabella e il grafico R12) e il saldo = differenza - rata.

# Iperammortamento (legge 199/2025, art. 1 commi 427-436; DI MIMIT-MEF 7 maggio 2026, art. 8 e Allegato 1 sez. II)
IPER_MASSIMALI_FV = [(20, 1420, 1500), (200, 1120, 1200), (600, 1020, 1100), (1000, 910, 1000), (1e12, 840, 940)]
                                        # (fino a kWp, €/kW moduli lettera b, €/kW moduli lettera c) - Allegato 1
IPER_ALFA_FV = [(20, 2.0), (200, 1.5), (600, 1.5), (1000, 1.2), (1e12, 1.0)]   # coefficiente α (Tabella 2b), fotovoltaico
IPER_SCAGLIONI = [(2.5e6, 1.80), (10e6, 1.00), (20e6, 0.50)]                   # maggiorazione per scaglioni di investimento
IPER_LIMITE_FABBISOGNO = 1.05           # producibilità massima attesa / fabbisogno della struttura produttiva


_MARGINI_RELAZIONE = None                # (alto, basso, lato) in cm per la prossima relazione; None = 2,5 / 2,5 / 2,2


def bolletta_e_differenza(fl):
    """Flussi annui con le colonne della relazione per configurazioni: bolletta (senza impianto), costi di esercizio
    complessivi (esercizio + sostituzioni) e differenza flusso - bolletta."""
    fl = fl.copy()
    fl["bolletta_EUR"] = fl.costo_energia_senza_impianto_EUR
    fl["costi_EUR"] = fl.opex_EUR + fl.sost_inverter_EUR + fl.sost_bess_EUR
    fl["differenza_EUR"] = fl.flusso_EUR - fl.bolletta_EUR
    return fl


def mutuo_per(capex, n_anni):
    """Mutuo applicato a un investimento (capitale più vicino) con le rate anno per anno; None senza MUTUI."""
    if not MUTUI:
        return None
    cap, rata, n = min(MUTUI, key=lambda m: (abs(m[0] - capex), m[0]))
    rate = np.array([rata * min(12, max(0, n - 12 * k)) for k in range(n_anni)])
    return dict(capitale=cap, rata=rata, n=int(n), rate=rate, anni=int(math.ceil(n / 12)), interessi=rata * n - cap,
                resto=cap - capex)


def flussi_mensili(sc, r, fl):
    """Flussi di cassa del primo anno mese per mese, coerenti con la riga del primo anno di valuta(): vendita,
    risparmio ('sito') e arbitraggio dalle serie quartorarie; premio dell'anno ripartito sui mesi in proporzione
    all'energia condivisa ('distanza') o autoconsumata ('sito'); costi di esercizio e sostituzioni in parti uguali.
    Bolletta = consumi x prezzo di acquisto (senza impianto); differenza = flusso - bolletta."""
    Q = sc.q_anno
    dist = str(CONFIGURAZIONE).strip().lower() == "distanza"
    mese = np.repeat(np.asarray(sc.giorni[:sc.giorni_anno].to_period("M").astype(str)), Q_GIORNO)
    cons, pa, pv = sc.consumi[:Q], sc.p_acq[:Q], sc.p_ven[:Q]
    uscita = (r["diretto"] + r["scarica"] + r["immissione"])[:Q] if dist else r["immissione"][:Q]
    arb = (r["scarica_arb"] - r["carica_rete"])[:Q] * pa
    d = pd.DataFrame({"mese": mese, "consumo_kWh": cons, "produzione_kWh": r["pv"][:Q], "immessa_kWh": uscita,
                      "ricavi_vendita_EUR": uscita * pv,
                      "risparmio_bolletta_EUR": 0.0 if dist else cons * pa - (r["prelievo"] + r["carica_rete"])[:Q] * pa - arb,
                      "arbitraggio_EUR": arb, "bolletta_EUR": cons * pa,
                      "quota_premio": 0.0 if dist else (r["diretto"] + r["scarica"])[:Q]})
    m = d.groupby("mese", sort=False).sum()
    if dist:
        ch = pd.Series(r["condivisa_h"][:Q // 4]).groupby(mese[::4]).sum()
        m["quota_premio"] = ch.reindex(m.index).values
        m["condivisa_kWh"] = m.quota_premio
    a1 = fl.iloc[0]
    tot_q = m.quota_premio.sum()
    m["premio_EUR"] = a1.incentivo_autoconsumo_EUR * (m.quota_premio / tot_q if tot_q > 0 else 1 / len(m))
    m["costi_esercizio_EUR"] = (a1.opex_EUR + a1.sost_inverter_EUR + a1.sost_bess_EUR) / len(m)
    m["flusso_impianto_EUR"] = (m.ricavi_vendita_EUR + m.risparmio_bolletta_EUR + m.arbitraggio_EUR + m.premio_EUR
                                + m.costi_esercizio_EUR)
    m["differenza_EUR"] = m.flusso_impianto_EUR - m.bolletta_EUR
    m = m.drop(columns="quota_premio").reset_index()
    for col, ann in (("flusso_impianto_EUR", "flusso_EUR"), ("bolletta_EUR", "costo_energia_senza_impianto_EUR")):
        if abs(m[col].sum() - a1[ann]) > 1e-3 * max(1.0, abs(a1[ann])):
            print(f"   ! Flussi mensili: la somma dei mesi di {col} ({m[col].sum():.0f}) non torna con l'anno ({a1[ann]:.0f})")
    return m


def grafico_flussi_annui(c, file):
    """R11: flusso di cassa dell'impianto, bolletta (uscita) e differenza, anno per anno."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    fl = c["fl"]
    with plt.rc_context({"font.size": 12, "axes.grid": False, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.titlesize": 13, "axes.titleweight": "bold"}):
        fig, ax = plt.subplots(figsize=(10, 4.6))
        x, w = fl.anno.values, 0.38
        ax.bar(x - w / 2, fl.flusso_EUR / 1000, w, color="#2e8b57", label="Flusso di cassa dell'impianto")
        ax.bar(x + w / 2, -fl.bolletta_EUR / 1000, w, color="#9aa5b1", label="Bolletta dell'energia (uscita)")
        ax.plot(x, fl.differenza_EUR / 1000, "o-", color="#1b4f72", lw=2, label="Differenza (impianto - bolletta)")
        ax.axhline(0, color="black", lw=0.8)
        ax.set_xticks(x[::2], [str(v) for v in x[::2]])
        ax.set_ylabel("Migliaia di €")
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: _it(v)))
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=3, fontsize=10.5)
        ax.set_title(f"Flusso di cassa dell'impianto e bolletta, anno per anno - {_cfg(c['kwp'], c['kwh'], True)}")
        fig.savefig(file, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)
    return file


def grafico_mutuo(c, file):
    """R12: entrate dell'impianto contro bolletta e rata del mutuo, con il saldo, anno per anno."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    fl, mu = c["fl"], c["mutuo"]
    with plt.rc_context({"font.size": 12, "axes.grid": False, "axes.spines.top": False, "axes.spines.right": False,
                         "axes.titlesize": 13, "axes.titleweight": "bold"}):
        fig, ax = plt.subplots(figsize=(10, 4.6))
        x, w = fl.anno.values, 0.38
        ax.bar(x - w / 2, fl.flusso_EUR / 1000, w, color="#2e8b57", label="Flusso di cassa dell'impianto")
        ax.bar(x + w / 2, -fl.bolletta_EUR / 1000, w, color="#9aa5b1", label="Bolletta (uscita)")
        ax.bar(x + w / 2, -mu["rate"] / 1000, w, bottom=-fl.bolletta_EUR / 1000, color="#c0504d",
               label="Rate del mutuo (uscita)")
        ax.plot(x, (fl.differenza_EUR - mu["rate"]) / 1000, "o-", color="#1b4f72", lw=2, label="Saldo")
        ax.axhline(0, color="black", lw=0.8)
        ax.set_xticks(x[::2], [str(v) for v in x[::2]])
        ax.set_ylabel("Migliaia di €")
        ax.yaxis.grid(True, alpha=.3)
        ax.set_axisbelow(True)
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: _it(v)))
        ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=4, fontsize=10.5)
        ax.set_title(f"Impianto, bolletta e mutuo, anno per anno - {_cfg(c['kwp'], c['kwh'], True)}")
        fig.savefig(file, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)
    return file


def _iper_fascia(tabella, kwp):
    return next(x for x in tabella if kwp <= x[0])


def _iper_maggiorazione(costo):
    """Maggiorazione (deduzione aggiuntiva) per scaglioni: 180% fino a 2,5 M€, 100% fino a 10 M€, 50% fino a 20 M€."""
    tot, prima = 0.0, 0.0
    for fino, perc in IPER_SCAGLIONI:
        tot += max(min(costo, fino) - prima, 0) * perc
        prima = fino
    return tot


def iperammortamento(conf, fabbisogno_kWh, prod_kwh_kwp):
    """Sezione agevolata e beneficio fiscale di ogni configurazione (art. 8 del decreto attuativo). La producibilità
    attesa (PVGIS, kWh/kWp x kWp) non può superare il 105% del fabbisogno: se l'intero campo lo supera si agevola una
    sezione da IPER_SEZIONE_KWP (None = il multiplo di 50 kWp più grande entro il limite) con tutta la batteria."""
    lim = IPER_LIMITE_FABBISOGNO * fabbisogno_kWh
    kwp_max = lim / prod_kwh_kwp
    sez_auto = IPER_SEZIONE_KWP or (math.floor(kwp_max / 50) * 50 if kwp_max >= 50 else math.floor(kwp_max))
    col = 1 if str(IPER_LETTERA_MODULI).strip().lower() == "b" else 2
    out = []
    for c in conf:
        k = c["k"]
        intero = prod_kwh_kwp * c["kwp"] <= lim
        sez = c["kwp"] if intero else min(sez_auto, c["kwp"])
        ekwp = k["CAPEX_FV"] / c["kwp"]
        fv_sez = ekwp * sez
        fv_max = _iper_fascia(IPER_MASSIMALI_FV, sez)[col] * sez
        fv_ag = min(fv_sez, fv_max)
        alfa = _iper_fascia(IPER_ALFA_FV, sez)[1]
        b_max = alfa * fv_ag
        ag = fv_ag + min(k["CAPEX_BESS"], b_max)
        magg = _iper_maggiorazione(ag)
        out.append(dict(c=c, intero=intero, sez=sez, ekwp=ekwp, fv_sez=fv_sez, fv_max=fv_max, fv_ag=fv_ag, alfa=alfa,
                        b_max=b_max, ag=ag, magg=magg, risp=magg * IPER_ALIQUOTA_IRES, fv_no=k["CAPEX_FV"] - fv_sez,
                        kwp_no=c["kwp"] - sez, prod_sez=prod_kwh_kwp * sez))
    return dict(lim=lim, kwp_max=kwp_max, righe=out, col=col)


def scrivi_relazione_configurazioni(A, path):
    """Relazione per configurazioni (struttura in testa alla sezione 12 ter). Le configurazioni sono quelle di
    RELAZIONE_CONFRONTO, tutte analizzate nel dettaglio e numerate 1, 2, 3..."""
    import re
    rel = A.get("relazione") or prepara_relazione(A)
    C = rel["conf"]
    nC = len(C)
    con_bess = CON_BESS and any(c["kwh"] > 0 for c in C)
    for i, c in enumerate(C, 1):
        c["n"] = i
        c["fl"] = bolletta_e_differenza(c["fl"])
        c["mutuo"] = mutuo_per(c["k"]["CAPEX"], len(c["fl"]))
    FG = grafici_relazione_globali(A, rel, os.path.join(rel["cartella"], "generali"))
    st = A["storico"]
    n_anni = VITA_UTILE
    anno1 = int(C[0]["fl"].anno.iloc[0])
    prod_media = float(np.mean(list(A["anni_meteo"].values())))
    fabb = float(st.values.sum())
    giorni_st = (st.index[-1] - st.index[0]).days + 1
    fabb_anno = fabb * 365 / giorni_st if not 360 <= giorni_st <= 370 else fabb
    con_mask = bool(FILE_MASCHERINA and os.path.exists(FILE_MASCHERINA))
    cfg = lambda c: _cfg(c["kwp"], c["kwh"], True)
    eur = lambda v: f"{_it(v)} €"
    pc = lambda v, d=1: _it(v, d, pct=True)
    mwh = lambda v, d=1: f"{_it(v / 1000, d)} MWh"
    parola = _n_parola(nC)
    blocchi, NF, NT = [], [0], [0]
    art = {"il": "l'", "Il": "L'", "dal": "dall'", "al": "all'", "del": "dell'", "nel": "nell'"}

    def eli(t):                                          # l'80%, dell'11%, l'1,9% (non: dal 1° gennaio)
        return re.sub(r"\b(il|Il|dal|al|del|nel) (?=(?:8|11(?![0-9.])|1(?![0-9.°])))", lambda m: art[m.group(1)], t)

    def par(t, **o):
        blocchi.append(("p", eli(t), dict(dict(j=True), **o)))

    def titolo(t, livello=1, pagina=False):
        if pagina:
            blocchi.append(("pb",))
        blocchi.append(("h", t, livello))

    def punto(t, pre=""):
        blocchi.append(("li", eli(t), pre))

    def figura(f, didascalia, frazione=0.93):
        if not (f and os.path.exists(f)):
            return None
        NF[0] += 1
        blocchi.append(("img", f, frazione))
        par(f"Figura {NF[0]} - {didascalia}", i=True, c=True, j=False)
        return NF[0]

    def figure_affiancate(voci, frazione=0.465):
        el = []
        for f, d in voci:
            if f and os.path.exists(f):
                NF[0] += 1
                el.append((f, f"Figura {NF[0]} - {d}"))
        if el:
            blocchi.append(("img2", el, frazione))

    def tabella(t, intest, righe, larg=None):
        NT[0] += 1
        par(f"Tabella {NT[0]} - {t}", i=True, c=True, j=False, kn=True)
        blocchi.append(("tab", intest, righe, larg))
        return NT[0]

    pf = lambda k=1: NF[0] + k                           # numero della prossima figura / tabella
    pt = lambda k=1: NT[0] + k
    mese_nome = lambda m: MESI_IT[int(m[5:7]) - 1]
    mese_breve = lambda m: f"{MESI_IT[int(m[5:7]) - 1][:3]} {m[:4]}"
    sito = INDIRIZZO or A["sito"]

    # ---- intestazione (solo senza mascherina: con la mascherina la copertina è la sua prima pagina)
    if not con_mask:
        par("RELAZIONE TECNICO-ECONOMICA", b=True, c=True, j=False)
        par(("IMPIANTO FOTOVOLTAICO CON SISTEMA DI ACCUMULO" if con_bess else "IMPIANTO FOTOVOLTAICO")
            + " IN AUTOCONSUMO A DISTANZA", b=True, c=True, j=False)
        par(f"Sito: {sito}" + (f" - Committente: {COMMITTENTE}" if COMMITTENTE else ""), c=True, j=False)
        par(f"Data: {date.today():%d/%m/%Y}", c=True, j=False)

    # ============================================================== 1. OBIETTIVO
    titolo("1. Obiettivo")
    par("La relazione valuta, sul piano tecnico ed economico, un impianto fotovoltaico"
        + (" abbinato a un sistema di accumulo elettrochimico (BESS)" if con_bess else "")
        + " a beneficio delle utenze " + (f"di {COMMITTENTE}" if COMMITTENTE else "del committente")
        + f", in configurazione di autoconsumo a distanza. L'impianto è situato presso {sito}.")
    par((TESTO_SCELTA_CONFIGURAZIONI.strip().rstrip(":.,") if TESTO_SCELTA_CONFIGURAZIONI else
         (f"Sono analizzate {parola} configurazioni" if nC > 1 else "È analizzata una configurazione"))
        + (", indicate come kWp di fotovoltaico + kWh di batteria:" if con_bess else ":"))
    for c in C:
        punto(f"{_it(c['kwp'])} kWp di fotovoltaico" + (f" e {_it(c['kwh'])} kWh di batteria" if con_bess else "")
              + ("." if c is C[-1] else ";"), f"Configurazione {c['n']}: ")
    modo = str(MODALITA_CRESCITA_CONSUMI).strip().lower()
    senza_aumento = modo == "nessuna" or (modo == "costante" and not AUMENTO_CONSUMI) or (
        modo == "lineare" and not CRESCITA_CONSUMI)
    par((f"Le {parola} configurazioni sono analizzate una per una, ciascuna in un capitolo dedicato, e poi messe a "
         "confronto. " if nC > 1 else "La configurazione è analizzata in un capitolo dedicato. ")
        + ("I consumi sono quelli effettivamente misurati, senza alcun aumento." if senza_aumento else
           f"Ai consumi misurati sono applicati i {descrizione_crescita()} (paragrafo 2.2)."))
    for nota in NOTE_OBIETTIVO or []:
        if str(nota).strip():
            par(str(nota).strip())
    par("Particolare attenzione è data ai flussi di cassa: da quali voci derivano e come si confrontano con la spesa per "
        "le bollette dell'energia, che il committente continua a sostenere. I flussi sono riportati mese per mese per il "
        f"primo anno di esercizio e anno per anno, con la media, per tutta la vita utile di {n_anni} anni."
        + (" Ai flussi e alla bolletta è aggiunta anche la rata del mutuo." if MUTUI else ""))
    par("Per \"copertura dei consumi\" (autosufficienza) si intende la quota dei consumi coperta con energia condivisa, "
        "cioè con l'energia che l'impianto immette in rete nella stessa ora in cui le utenze la consumano.")
    if IPERAMMORTAMENTO:
        par("Infine, la relazione presenta la possibilità di accedere all'iperammortamento introdotto dalla Legge di "
            "Bilancio 2026 per gli impianti da fonti rinnovabili in autoconsumo: i requisiti dell'articolo 8 del decreto "
            "attuativo, i limiti che ne derivano per questo impianto e il calcolo del beneficio fiscale "
            + (f"per ciascuna delle {parola} configurazioni." if nC > 1 else "per la configurazione analizzata."))

    # ============================================================== 2. DATI DI INGRESSO
    titolo("2. Dati di ingresso")
    titolo("2.1 Sito e autoconsumo a distanza", 2)
    par(f"Il sito si trova alle coordinate {_it(A['lat'], 4)} N, {_it(A['lon'], 4)} E. Nell'autoconsumo a distanza "
        "tutta l'energia prodotta è immessa in rete e venduta al prezzo di mercato; sull'energia condivisa con le utenze "
        f"del committente è riconosciuto un premio. Il premio sull'energia condivisa fino al "
        f"{pc(QUOTA_PREMIO_PRODUTTORE, 0)} dell'energia immessa resta al produttore; quello sull'eventuale parte "
        "eccedente deve essere destinato a finalità sociali ed è quindi escluso dai flussi di cassa, dal valore attuale "
        "netto e dal tempo di ritorno.")
    titolo("2.2 Consumi elettrici", 2)
    gior = st.sum(axis=1) if getattr(st, "ndim", 1) > 1 else st
    mens = gior.groupby(gior.index.to_period("M")).sum()
    mens = mens.groupby(mens.index.month).mean().sort_values()
    ordina = lambda ms: sorted(ms, key=lambda m: (m - 12) if m == 12 and 1 in ms else m)
    alti_m, bassi_m = ordina(list(mens.index[-2:])), ordina(list(mens.index[:2]))
    alti, bassi = [MESI_IT[m - 1] for m in alti_m], [MESI_IT[m - 1] for m in bassi_m]
    stag = lambda m: ("inverno", "primavera", "estate", "autunno")[(m % 12) // 3]
    agg = {"inverno": "invernali", "primavera": "primaverili", "estate": "estivi", "autunno": "autunnali"}
    s_alti = stag(alti_m[0]) if len({stag(m) for m in alti_m}) == 1 else None
    s_bassi = stag(bassi_m[0]) if len({stag(m) for m in bassi_m}) == 1 else None
    stagione_alta = s_alti
    par(f"I consumi quartorari forniti dal committente, sommati su tutti i punti di prelievo, ammontano a {mwh(fabb)} nel "
        f"periodo dal {st.index[0]:%d/%m/%Y} al {st.index[-1]:%d/%m/%Y}, con una potenza massima prelevata di "
        f"{_it(st.values.max() / DT, 1)} kW. I consumi sono "
        + (f"concentrati nei mesi {agg[s_alti]} ({_elenco(alti)})" if s_alti else f"più alti in {_elenco(alti)}")
        + " e sono " + (f"minimi in {s_bassi} ({_elenco(bassi)})." if s_bassi else f"più bassi in {_elenco(bassi)}."))
    cons1 = C[0]["fl"].consumo_kWh.iloc[0]
    scost = cons1 / fabb_anno - 1
    testo = (f"Per simulare {n_anni} anni di esercizio i consumi misurati sono estesi ricampionandoli: ogni giorno simulato "
             "riproduce un giorno reale dello stesso tipo (feriale, sabato o festivo) e della stessa stagione. ")
    if senza_aumento:
        testo += ("Non è applicato alcun aumento: i consumi simulati restano allineati a quelli misurati per tutta la vita "
                  "utile. Per effetto del ricampionamento i consumi del singolo anno simulato possono scostarsi "
                  f"leggermente da quelli misurati: nel primo anno sono {mwh(cons1)}"
                  + (f", circa il {round(abs(scost) * 100)}% {'in più' if scost > 0 else 'in meno'}."
                     if abs(scost) >= 0.005 else ", praticamente uguali."))
    elif modo == "costante":
        testo += (f"Ai consumi misurati è applicato un aumento del {_num(AUMENTO_CONSUMI * 100, 0, 1)}%"
                  + (f", {MOTIVO_AUMENTO_CONSUMI.strip().rstrip('.')}" if MOTIVO_AUMENTO_CONSUMI else "")
                  + f": i consumi del primo anno simulato sono {mwh(cons1)}.")
    else:
        testo += (f"Sono stati considerati i {descrizione_crescita()}: i consumi annui passano da {mwh(cons1)} nel "
                  f"{ANNO_INIZIO} a {mwh(C[0]['fl'].consumo_kWh.iloc[-1])} nel {ANNO_INIZIO + n_anni - 1}.")
    par(testo)
    titolo("2.3 Producibilità fotovoltaica", 2)
    falde = [f for f in FALDE if f.get("quota", 0) > 0]
    if len(falde) == 1:
        az = falde[0].get("azimut", 0)
        espo = "esposti a sud" if az == 0 else f"orientati di {_it(abs(az))}° verso {'ovest' if az > 0 else 'est'}"
        geom = f"con moduli {espo} e inclinati di {_it(falde[0].get('inclinazione', 30))}°"
    else:
        geom = "con moduli distribuiti su " + _elenco([f"{f['nome']} ({_it(f['quota'] * 100)}%)" for f in falde])
    anni_m = sorted(A["anni_meteo"])
    par(f"La produzione è stimata con il servizio PVGIS, che fornisce la produzione oraria degli anni {anni_m[0]}-"
        f"{anni_m[-1]} per le coordinate del sito, {geom}, ombreggiamento dell'orizzonte e perdite di sistema del "
        f"{_it(PERDITE_SISTEMA_PCT)}%. La producibilità media è di {_it(prod_media)} kWh/kWp all'anno. Ogni anno simulato "
        "usa il meteo di un anno storico diverso, estratto a caso, per riprodurre la variabilità reale. La resa dei moduli "
        f"diminuisce del {pc(DEGRADO_FV_PRIMO_ANNO)} nel primo anno e dello {_it(100 * DEGRADO_FV_ANNUO, 2)}% ogni anno "
        f"successivo (Figura {pf()})."
        + (f" La potenza dell'inverter è {_it(RAPPORTO_AC_DC, 2)} volte quella dei moduli: costa meno e lavora più a "
           "lungo vicino alla potenza nominale, dove il rendimento è più alto." if RAPPORTO_AC_DC and RAPPORTO_AC_DC < 1
           else ""))
    figura(FG.get("G1_producibilita"), "Producibilità annua del fotovoltaico per kWp installato: barre con il meteo di "
                                       "ogni anno simulato; tratteggio: resa dei moduli rispetto al nuovo", 0.83)
    titolo("2.4 Prezzi dell'energia", 2)
    p_ven1 = float(np.mean(A["sc"].p_ven[:A["sc"].q_anno]))
    par(f"L'energia immessa è venduta al prezzo zonale {ZONA_MERCATO} del mercato elettrico (GME), quarto d'ora per "
        f"quarto d'ora (media del primo anno {_it(p_ven1 * 1000, 1)} €/MWh). Il premio sull'energia condivisa è di "
        f"{_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh, costante per tutta la vita utile.")

    if MUTUI:
        titolo("2.5 Mutuo", 2)
        par((MUTUO_DESCRIZIONE.strip() + " " if MUTUO_DESCRIZIONE else "")
            + f"A ogni configurazione è applicato il mutuo con il capitale più vicino all'investimento (Tabella {pt()}).")
        ord_m = sorted(MUTUI)
        chi = {m[0]: [c for c in C if c["mutuo"]["capitale"] == m[0]] for m in ord_m}
        tabella("Piani di mutuo", ["Voce"] + [f"Mutuo da {eur(m[0])}" for m in ord_m],
                [["Numero di rate mensili"] + [str(int(m[2])) for m in ord_m],
                 ["Rata mensile"] + [f"{_it(m[1], 2)} €" for m in ord_m],
                 ["Rate in un anno"] + [eur(m[1] * 12) for m in ord_m],
                 ["Interessi complessivi"] + [eur(m[1] * m[2] - m[0]) for m in ord_m],
                 ["Configurazioni a cui è applicato"] + [
                     "\n".join(f"{c['n']} ({cfg(c)})" for c in chi[m[0]]) or "-" for m in ord_m]],
                [6.0] + [5.0] * len(ord_m))

    # ============================================================== 3. METODI
    titolo("3. Metodi")
    titolo("3.1 Calcolo dell'energia", 2)
    par(f"Per ogni quarto d'ora dei {n_anni} anni si confrontano la produzione dell'impianto e i consumi delle utenze. "
        "Il calcolo tiene conto " + ("della potenza e del rendimento della batteria, del suo invecchiamento e "
                                     if con_bess else "") + "del calo di resa dei moduli.")
    titolo("3.2 Flussi di cassa e bollette", 2)
    par("Il flusso di cassa dell'impianto di ogni anno (o mese) è la somma di tre voci:")
    punto("tutta l'energia immessa in rete, condivisa e non, è venduta al prezzo di mercato del quarto d'ora;",
          "Ricavi dalla vendita (+): ")
    punto(f"{_it(INCENTIVO_AUTOCONSUMO_EUR_KWH, 3)} €/kWh su ogni kWh di energia condivisa, per la parte che resta al "
          "produttore;", "Premio sull'energia condivisa (+): ")
    punto("manutenzione e gestione del fotovoltaico" + (" e della batteria." if con_bess else "."),
          "Costi di esercizio (−): ")
    v_ven, v_acq, v_op = VARIAZIONE_PREZZO_VENDITA, VARIAZIONE_PREZZO_ACQUISTO, INFLAZIONE_OPEX
    if abs(v_ven - v_acq) < 1e-12 and abs(v_acq - v_op) < 1e-12:
        par(f"Per tutta la vita utile prezzi dell'energia, bolletta e costi di esercizio tengono conto di un'inflazione "
            f"del {_num(v_ven * 100, 0, 1)}% all'anno." if v_ven else
            "Prezzi dell'energia, bolletta e costi di esercizio sono mantenuti costanti per tutta la vita utile.")
    else:
        q = lambda v, nome: f"{nome} varia del {_num(v * 100, 0, 1)}% all'anno" if v else f"{nome} resta costante"
        par("Negli anni " + _elenco([q(v_ven, "il prezzo di vendita"), q(v_acq, "la bolletta"),
                                     q(v_op, "il costo di esercizio")]) + ".")
    par("Il flusso di cassa dell'impianto non comprende la bolletta. In autoconsumo a distanza il committente non ha uno "
        "sconto in bolletta: continua a pagare al proprio fornitore tutta l'energia consumata, e la bolletta è la stessa "
        "con o senza impianto. Per questo la bolletta non entra nel tempo di ritorno e nel valore attuale netto, che "
        "misurano ciò che cambia grazie all'impianto.")
    par("Per mostrare l'effetto sulla cassa complessiva del committente, per ogni configurazione la relazione affianca al "
        "flusso dell'impianto la bolletta stimata e la differenza tra i due:")
    punto("se positiva, i ricavi dell'impianto pagano tutta l'energia consumata e avanza la cifra indicata; se negativa, "
          "è la parte della bolletta che resta da pagare.", "Differenza = flusso dell'impianto − bolletta: ")
    if MUTUI:
        punto("è quanto resta (o manca) in cassa dopo aver pagato sia la bolletta sia il mutuo.",
              "Saldo = differenza − rate del mutuo: ")
        par("Senza impianto la differenza sarebbe pari all'intera bolletta, con segno negativo, e non ci sarebbe il mutuo: per "
            "capire se l'impianto conviene alla cassa il saldo va quindi confrontato con la bolletta, che si pagherebbe "
            "comunque. Il mutuo non entra nel tempo di ritorno e nel valore attuale netto, che misurano l'impianto "
            "indipendentemente da come viene pagato.")
    else:
        par("Senza impianto la differenza sarebbe pari all'intera bolletta, con segno negativo. La rata dell'eventuale "
            "finanziamento si aggiungerà come ulteriore uscita.")
    titolo("3.3 Indicatori", 2)
    punto("anni necessari perché la somma dei flussi di cassa dell'impianto ripaghi l'investimento iniziale;",
          "Tempo di ritorno: ")
    punto(f"guadagno complessivo nei {n_anni} anni, al netto dell'investimento, con i flussi futuri riportati al valore "
          f"di oggi (tasso del {_num(TASSO_ATTUALIZZAZIONE * 100, 0, 1)}%).", "Valore attuale netto (VAN): ")

    # ============================================================== 4... CONFIGURAZIONI
    campi = {}                                           # kWp -> (configurazione, tabella) del primo campo descritto
    for c in C:
        num = 3 + c["n"]
        c["num"] = num
        k, fl, m, bil, mu = c["k"], c["fl"], c["mensile"], c["bil"], c["mutuo"]
        a1 = fl.iloc[0]
        ok_pbp = not np.isnan(k["PbP"])
        dirc = os.path.dirname(c["fig"]["R1_consumi_e_produzione_mensili"])
        titolo(f"{num}. Configurazione {c['n']}: {cfg(c)}", pagina=True)
        # ---- sintesi
        titolo(f"{num}.1 In sintesi", 2)
        par(f"L'investimento è di {eur(k['CAPEX'])}"
            + (f": {eur(k['CAPEX_FV'])} per il fotovoltaico da {_it(c['kwp'])} kWp e {eur(k['CAPEX_BESS'])} per la "
               f"batteria da {_it(c['kwh'])} kWh" if c["kwh"] > 0 else "") + ". "
            f"L'impianto copre il {pc(a1.autosufficienza_pct)} dei consumi nel primo anno e il "
            f"{pc(k['autosufficienza_pct'])} in media sui {n_anni} anni. "
            + (f"L'investimento rientra in {_it(k['PbP'], 1)} anni" if ok_pbp
               else f"L'investimento non rientra entro {n_anni} anni")
            + f" e il valore attuale netto a {n_anni} anni è di {eur(k['VAN'])}. In media l'impianto genera "
            f"{eur(fl.flusso_EUR.mean())} all'anno, contro una bolletta media di {eur(fl.bolletta_EUR.mean())}: la "
            f"differenza media è di {eur(fl.differenza_EUR.mean())} all'anno (Tabella {pt()}).")
        righe = ([["Investimento fotovoltaico", eur(k["CAPEX_FV"]), "-"],
                  ["Investimento batteria", eur(k["CAPEX_BESS"]), "-"]] if c["kwh"] > 0 else [])
        righe += [["Investimento totale", eur(k["CAPEX"]), "-"],
                  ["Produzione", mwh(a1.produzione_kWh), mwh(fl.produzione_kWh.mean())],
                  ["Energia condivisa", mwh(a1.energia_condivisa_kWh), mwh(fl.energia_condivisa_kWh.mean())],
                  ["Copertura dei consumi", pc(a1.autosufficienza_pct), pc(k["autosufficienza_pct"])],
                  ["Energia immessa non condivisa", mwh(a1.immissione_kWh), mwh(fl.immissione_kWh.mean())],
                  ["Flusso di cassa dell'impianto", eur(a1.flusso_EUR), eur(fl.flusso_EUR.mean())],
                  ["Bolletta dell'energia (stima)", eur(a1.bolletta_EUR), eur(fl.bolletta_EUR.mean())],
                  ["Differenza impianto - bolletta", eur(a1.differenza_EUR), eur(fl.differenza_EUR.mean())],
                  *([[f"Rate del mutuo (per {mu['anni']} anni)", eur(mu["rate"][0]), "-"],
                     ["Saldo dopo bolletta e mutuo", eur(a1.differenza_EUR - mu["rate"][0]),
                      eur((fl.differenza_EUR - mu["rate"]).mean())]] if mu else []),
                  ["Tempo di ritorno", "-", f"{_it(k['PbP'], 1)} anni" if ok_pbp else f"oltre {n_anni} anni"],
                  [f"Valore attuale netto a {n_anni} anni", "-", eur(k["VAN"])]]
        tabella(f"Risultati principali della configurazione {cfg(c)}",
                ["Grandezza", f"Primo anno ({anno1})", f"Media {n_anni} anni"], righe, [7.0, 4.2, 4.2])

        # ---- energia nel corso dell'anno
        titolo(f"{num}.2 L'energia nel corso dell'anno", 2)
        mm = bil[bil.mese != "TOTALE"].reset_index(drop=True)
        cop = mm.energia_condivisa_kWh / mm.consumo_kWh
        imin, imax = int(cop.idxmin()), int(cop.idxmax())
        m_min = mese_nome(mm.mese[mm.produzione_kWh.idxmin()])
        m_max = mese_nome(mm.mese[mm.produzione_kWh.idxmax()])
        deficit = [mese_nome(x) for x, pr, co in zip(mm.mese, mm.produzione_kWh, mm.consumo_kWh) if pr < co]
        par(f"La Figura {pf()} confronta mese per mese, nel primo anno, i consumi, la produzione del fotovoltaico"
            + (" e l'energia fornita dalla batteria" if c["kwh"] > 0 else "") + f"; la Tabella {pt()} riporta i valori. "
            + (f"La produzione supera i consumi in tutti i mesi tranne {_elenco(deficit)}. " if deficit else
               "La produzione supera i consumi in tutti i mesi. ")
            + f"La copertura dei consumi va dal {pc(cop.min())} di {mese_nome(mm.mese[imin])} al {pc(cop.max())} di "
            f"{mese_nome(mm.mese[imax])}."
            + (f" Nel primo anno la batteria compie {_it(a1.cicli_equivalenti)} cicli completi equivalenti."
               if c["kwh"] > 0 and "cicli_equivalenti" in fl else ""))
        figura(c["fig"]["R1_consumi_e_produzione_mensili"], "Consumi, produzione del fotovoltaico"
               + (" ed energia fornita dalla batteria" if c["kwh"] > 0 else "") + f", mese per mese ({anno1}) - {cfg(c)}")
        rr = [[mese_breve(x), _it(co / 1000, 1), _it(pr / 1000, 1), _it(ec / 1000, 1), _it(nc / 1000, 1),
               _it(rt / 1000, 1), pc(ec / co)]
              for x, co, pr, ec, nc, rt in zip(mm.mese, mm.consumo_kWh, mm.produzione_kWh, mm.energia_condivisa_kWh,
                                               mm.immissione_kWh, mm.prelievo_kWh)]
        t = bil[bil.mese == "TOTALE"].iloc[0]
        rr.append(["Totale", _it(t.consumo_kWh / 1000, 1), _it(t.produzione_kWh / 1000, 1),
                   _it(t.energia_condivisa_kWh / 1000, 1), _it(t.immissione_kWh / 1000, 1), _it(t.prelievo_kWh / 1000, 1),
                   pc(t.energia_condivisa_kWh / t.consumo_kWh)])
        tabella(f"Bilancio mensile dell'energia [MWh], {anno1} - {cfg(c)}",
                ["Mese", "Consumi", "Produzione", "Energia condivisa", "Immessa non condivisa", "Consumi non coperti",
                 "Copertura"], rr, [2.2, 2.1, 2.3, 2.5, 2.6, 2.5, 2.2])
        par(f"La Figura {pf()} mostra la giornata media di ogni mese del primo anno, ora per ora: la linea blu sono i "
            "consumi, la linea arancione la produzione del fotovoltaico; le aree colorate indicano da dove arriva "
            "l'energia consumata (direttamente dal fotovoltaico" + (", dalla batteria" if c["kwh"] > 0 else "")
            + " o dalla rete) e, sotto lo zero, l'energia venduta alla rete. "
            f"La Figura {pf(2)} ingrandisce due giornate tipiche: {m_min}, il mese con meno sole, e {m_max}, il mese con "
            "più sole. "
            + ("Nelle ore centrali il fotovoltaico copre i consumi e carica la batteria, e la produzione che avanza è "
               "venduta alla rete; dopo il tramonto i consumi sono coperti dalla batteria finché non si scarica, poi "
               "dalla rete." if c["kwh"] > 0 else
               "Nelle ore centrali il fotovoltaico copre i consumi e la produzione che avanza è venduta alla rete; nelle "
               "altre ore i consumi sono coperti dalla rete."))
        figura(c["fig"].get("01"), f"Giornata media di ogni mese ({anno1}): consumi, produzione del fotovoltaico, "
               "energia fornita " + ("dalla batteria e " if c["kwh"] > 0 else "") + "dalla rete, energia venduta alla "
               f"rete (sotto lo zero) - {cfg(c)}")
        figura(c["fig"].get("R4_giornata_tipica"), f"Giornata tipica di {m_min} e di {m_max} {anno1} - {cfg(c)}")
        tot = fl[["consumo_kWh", "produzione_kWh", "energia_condivisa_kWh", "immissione_kWh"]].sum()
        perd = 1 - (tot.energia_condivisa_kWh + tot.immissione_kWh) / tot.produzione_kWh
        soc_tot = fl.premio_sociale_EUR.sum()
        par(f"Dell'energia prodotta, il {pc(tot.energia_condivisa_kWh / tot.produzione_kWh)} è condiviso e riceve il "
            f"premio, il {pc(tot.immissione_kWh / tot.produzione_kWh)} è venduto al solo prezzo di mercato e il "
            f"{pc(perd)} è perso nei rendimenti " + ("della batteria e " if c["kwh"] > 0 else "") + "delle conversioni."
            + (f" Una parte dell'energia condivisa supera il {pc(QUOTA_PREMIO_PRODUTTORE, 0)} dell'energia immessa: il "
               f"premio su questa parte ({eur(soc_tot)} in {n_anni} anni, {eur(soc_tot / n_anni)} all'anno in media) va "
               "a finalità sociali e non entra nei flussi di cassa." if soc_tot > 1 else ""))
        figura(c["fig"].get("R2_origine_e_destinazione_energia"), "Consumi coperti con energia condivisa (a sinistra) e "
               f"destinazione dell'energia prodotta (a destra) nei {n_anni} anni - {cfg(c)}")

        # ---- flussi di cassa e bolletta nel primo anno
        titolo(f"{num}.3 Flussi di cassa e bolletta nel primo anno", 2)
        costi1 = a1.costi_EUR
        par(f"Nel primo anno l'impianto immette in rete {mwh(a1.energia_immessa_totale_kWh)}, venduti a un prezzo medio "
            f"di {_it(a1.ricavi_immissione_EUR / a1.energia_immessa_totale_kWh, 3)} €/kWh: "
            f"{eur(a1.ricavi_immissione_EUR)} di ricavi. "
            + (f"Il premio sui {mwh(a1.energia_condivisa_kWh)} di energia condivisa vale "
               f"{eur(a1.incentivo_autoconsumo_EUR)}. " if a1.premio_sociale_EUR < 1 else
               f"Dei {mwh(a1.energia_condivisa_kWh)} di energia condivisa, {mwh(a1.condivisa_premio_produttore_kWh)} "
               f"(il {pc(QUOTA_PREMIO_PRODUTTORE, 0)} dell'energia immessa) danno al produttore un premio di "
               f"{eur(a1.incentivo_autoconsumo_EUR)}; il premio sui restanti {mwh(a1.condivisa_premio_sociale_kWh)} "
               f"({eur(a1.premio_sociale_EUR)}) va a finalità sociali. ")
            + (f"L'arbitraggio della batteria vale {eur(a1.arbitraggio_EUR)}. " if abs(a1.arbitraggio_EUR) > 1 else "")
            + f"Tolti i costi di esercizio, {eur(-costi1)}, il flusso di cassa dell'impianto è di {eur(a1.flusso_EUR)}. "
            f"Nello stesso anno la bolletta dell'energia è stimata in {eur(a1.bolletta_EUR)} ({mwh(a1.consumo_kWh)} a "
            f"{_it(a1.bolletta_EUR / a1.consumo_kWh, 3)} €/kWh in media): "
            + ((f"i ricavi dell'impianto la coprono interamente e avanzano {eur(a1.differenza_EUR)}, prima delle rate del "
                f"mutuo (paragrafo {num}.4)." if a1.differenza_EUR >= 0 else
                f"i ricavi dell'impianto ne coprono il {pc(a1.flusso_EUR / a1.bolletta_EUR)} e restano da pagare "
                f"{eur(-a1.differenza_EUR)}, a cui si aggiungono le rate del mutuo (paragrafo {num}.4).") if mu else
               f"i ricavi dell'impianto la coprono interamente e avanzano {eur(a1.differenza_EUR)}: una somma che "
               "potrebbe quindi essere destinata al pagamento di una rata di mutuo."
               if a1.differenza_EUR >= 0 and fl.differenza_EUR.mean() >= 0 else
               f"i ricavi dell'impianto la coprono e avanzano {eur(a1.differenza_EUR)}; nella media dei {n_anni} anni, però, "
               f"restano da pagare {eur(-fl.differenza_EUR.mean())} all'anno, quindi non c'è un margine stabile per una rata "
               "di mutuo." if a1.differenza_EUR >= 0 else
               f"i ricavi dell'impianto ne coprono il {pc(a1.flusso_EUR / a1.bolletta_EUR)} e restano da pagare "
               f"{eur(-a1.differenza_EUR)}: non avanza quindi alcuna somma per il pagamento di una rata di mutuo, che "
               "andrebbe ad aggiungersi a questa cifra."))
        neg = [mese_nome(x) for x, d_ in zip(m.mese, m.differenza_EUR) if d_ < 0]
        if not neg:
            t_neg = "la differenza è positiva in tutti i mesi. "
        elif len(neg) == len(m):
            t_neg = "la differenza è negativa in tutti i mesi. "
        else:
            t_neg = f"la differenza è negativa solo in {_elenco(neg)} e positiva negli altri mesi. "
        par(f"La Tabella {pt()} mostra l'andamento mese per mese. Il flusso dell'impianto segue la produzione e la bolletta "
            "segue i consumi" + (f", che sono più alti {dict(inverno='in inverno', primavera='in primavera', estate=chr(100) + chr(39) + 'estate', autunno=chr(105) + 'n autunno')[stagione_alta]}"
                                  if stagione_alta else "") + ": " + t_neg + "Il premio dell'anno è ripartito sui mesi in proporzione "
            f"all'energia condivisa e i costi di esercizio in parti uguali ({eur(-costi1 / 12)} al mese); il premio è "
            "pagato dal GSE con tempi propri, per cui l'incasso effettivo può essere spostato rispetto al mese di "
            "produzione.")
        ven = m.ricavi_vendita_EUR + m.arbitraggio_EUR
        rr = [[mese_breve(x), _it(a_), _it(b_), _it(cc), _it(f_), _it(-bo), _it(d_)] for x, a_, b_, cc, f_, bo, d_ in
              zip(m.mese, ven, m.premio_EUR, m.costi_esercizio_EUR, m.flusso_impianto_EUR, m.bolletta_EUR,
                  m.differenza_EUR)]
        rr.append(["Totale", _it(ven.sum()), _it(m.premio_EUR.sum()), _it(m.costi_esercizio_EUR.sum()),
                   _it(m.flusso_impianto_EUR.sum()), _it(-m.bolletta_EUR.sum()), _it(m.differenza_EUR.sum())])
        if mu:
            for riga, d_ in zip(rr, list(m.differenza_EUR) + [m.differenza_EUR.sum()]):
                r_ = mu["rate"][0] / (12 if riga[0] != "Totale" else 1)
                riga += [_it(-r_), _it(d_ - r_)]
        tabella(f"Flussi di cassa e bolletta mese per mese [€], {anno1} - {cfg(c)}",
                ["Mese", "Ricavi vendita", "Premio", "Costi di esercizio", "Flusso impianto", "Bolletta", "Differenza"]
                + (["Rata mutuo", "Saldo"] if mu else []),
                rr, [2.05, 1.65, 1.65, 1.85, 2.0, 1.8, 2.15, 1.6, 2.0] if mu else [2.0, 2.5, 2.2, 2.5, 2.5, 2.3, 2.4])

        # ---- flussi di cassa e bolletta negli anni
        if mu:                                           # un solo paragrafo, una tabella e un grafico
            q = mu["anni"]
            saldo = fl.differenza_EUR.values - mu["rate"]
            fl_m, bo_m = fl.flusso_EUR.values[:q].mean(), fl.bolletta_EUR.values[:q].mean()
            r_a = mu["rate"][:q].mean()
            dopo = fl.differenza_EUR.values[q:]
            titolo(f"{num}.4 Flussi di cassa, bolletta e mutuo negli anni", 2)
            par(f"A questa configurazione è applicato il mutuo da {eur(mu['capitale'])}: {mu['n']} rate mensili da "
                f"{_it(mu['rata'], 2)} €, cioè {eur(mu['rate'][0])} all'anno per {q} anni. "
                + (f"Il mutuo copre l'intero investimento e restano {eur(mu['resto'])}." if mu["resto"] > 0.5 else
                   f"Il mutuo non copre l'intero investimento: restano {eur(-mu['resto'])} da pagare con mezzi propri."
                   if mu["resto"] < -0.5 else "Il mutuo copre esattamente l'investimento.")
                + f" La Tabella {pt()} e la Figura {pf()} mettono insieme, anno per anno, impianto, mutuo e bolletta: il saldo è il "
                "flusso dell'impianto meno le rate e la bolletta.")
            su = np.flatnonzero(fl.flusso_EUR.values[:q] < mu["rate"][:q])
            par((f"Negli anni del mutuo l'impianto genera in media {eur(fl_m)} all'anno, contro {eur(r_a)} di rate: "
                 + (f"l'impianto paga da solo il mutuo e avanzano in media {eur(fl_m - r_a)} all'anno, che riducono la spesa "
                    "per la bolletta. " if fl_m >= r_a else
                    f"mancano in media {eur(r_a - fl_m)} all'anno, che si aggiungono alla bolletta. ")
                 + (f"Fanno eccezione gli anni {_elenco([str(int(fl.anno.iloc[i])) for i in su])}, in cui il flusso è "
                    "inferiore alle rate. " if fl_m >= r_a and 0 < len(su) < q else ""))
                + f"In questi anni il committente spende in media {eur(-saldo[:q].mean())} all'anno tra bolletta e mutuo, al "
                f"netto dei ricavi dell'impianto; senza impianto spenderebbe {eur(bo_m)} per la sola bolletta."
                if saldo[:q].mean() < 0 else
                f"Negli anni del mutuo l'impianto genera in media {eur(fl_m)} all'anno: paga le rate ({eur(r_a)}) e la "
                f"bolletta ({eur(bo_m)}) e avanzano {eur(saldo[:q].mean())}.")
            if len(dopo):
                par(f"Dal {int(fl.anno.iloc[q])}, finito il mutuo, "
                    + (f"i ricavi dell'impianto pagano tutta la bolletta e avanzano in media {eur(dopo.mean())} all'anno. "
                       if dopo.mean() >= 0 else
                       f"della bolletta restano da pagare in media {eur(-dopo.mean())} all'anno, contro i "
                       f"{eur(fl.bolletta_EUR.values[q:].mean())} che si pagherebbero senza impianto. ")
                    + f"In {n_anni} anni la spesa complessiva per bolletta e mutuo, al netto dei ricavi dell'impianto, è di "
                    f"{eur(max(-(saldo.sum() + mu['resto']), 0))}, contro {eur(fl.bolletta_EUR.sum())} di sola bolletta senza "
                    f"impianto: il risparmio è di {eur(saldo.sum() + mu['resto'] + fl.bolletta_EUR.sum())}.")
            par("I ricavi variano con il meteo dell'anno e risentono del calo di resa dei moduli"
                + (" e dell'invecchiamento della batteria" if c["kwh"] > 0 else "")
                + ". La colonna \"Cumulato\" è la somma dei flussi dell'impianto meno l'investimento, senza mutuo e bolletta: "
                + (f"diventa positiva dopo {_it(k['PbP'], 1)} anni, il tempo di ritorno, e " if ok_pbp else "")
                + (f"dopo {n_anni} anni arriva a {eur(fl.cumulato_EUR.iloc[-1])}, che riportati al valore di oggi sono "
                   f"{eur(k['VAN'])}, il valore attuale netto." if fl.cumulato_EUR.iloc[-1] >= 0 else
                   f"dopo {n_anni} anni mancano ancora {eur(-fl.cumulato_EUR.iloc[-1])}."))
            ven_a = (fl.ricavi_immissione_EUR + fl.arbitraggio_EUR).values
            col = [ven_a, fl.incentivo_autoconsumo_EUR.values, fl.costi_EUR.values, fl.flusso_EUR.values, -mu["rate"],
                   -fl.bolletta_EUR.values, saldo]
            zero = lambda j, v: "-" if j == 4 and abs(v) < 0.5 else _it(v)
            rr = [[str(int(a_))] + [zero(j, x[i]) for j, x in enumerate(col)] + [_it(fl.cumulato_EUR.iloc[i])]
                  for i, a_ in enumerate(fl.anno)]
            y0, y1, y2 = int(fl.anno.iloc[0]), int(fl.anno.iloc[q - 1]), int(fl.anno.iloc[-1])
            for eti, z in ((f"Media {y0}-{y1}", slice(0, q)), (f"Media {y1 + 1}-{y2}", slice(q, None)),
                           (f"Media {n_anni} anni", slice(None))):
                if len(col[0][z]):
                    rr.append([eti] + [zero(j, x[z].mean()) for j, x in enumerate(col)] + ["-"])
            tabella(f"Flussi di cassa, mutuo e bolletta anno per anno [€] - {cfg(c)} (investimento di {eur(k['CAPEX'])} "
                    "compreso nel cumulato)", ["Anno", "Ricavi vendita", "Premio", "Costi di esercizio", "Flusso impianto",
                                               "Rate mutuo", "Bolletta", "Saldo", "Cumulato"], rr,
                    [2.15, 1.7, 1.7, 1.85, 1.9, 1.75, 1.9, 1.9, 2.1])
            figura(grafico_mutuo(c, os.path.join(dirc, "R12_impianto_bolletta_mutuo.png")),
                   f"Flusso di cassa dell'impianto, bolletta e rate del mutuo, con il saldo, anno per anno - {cfg(c)}")
        else:
            titolo(f"{num}.4 Flussi di cassa e bolletta negli anni", 2)
            par(f"La Tabella {pt()} riporta le stesse voci anno per anno, con la media sui {n_anni} anni. I ricavi variano con "
                "il meteo dell'anno e risentono del calo di resa dei moduli"
                + (" e dell'invecchiamento della batteria" if c["kwh"] > 0 else "")
                + ". La colonna \"Cumulato\" è la somma dei flussi dell'impianto meno l'investimento: quando diventa positiva "
                "l'investimento è ripagato.")
            ven_a = fl.ricavi_immissione_EUR + fl.arbitraggio_EUR
            rr = [[str(int(a_)), _it(v_), _it(p_), _it(c_), _it(f_), _it(-b_), _it(d_), _it(cu)] for a_, v_, p_, c_, f_, b_, d_, cu
                  in zip(fl.anno, ven_a, fl.incentivo_autoconsumo_EUR, fl.costi_EUR, fl.flusso_EUR, fl.bolletta_EUR,
                         fl.differenza_EUR, fl.cumulato_EUR)]
            rr.append(["Media", _it(ven_a.mean()), _it(fl.incentivo_autoconsumo_EUR.mean()), _it(fl.costi_EUR.mean()),
                       _it(fl.flusso_EUR.mean()), _it(-fl.bolletta_EUR.mean()), _it(fl.differenza_EUR.mean()), "-"])
            tabella(f"Flussi di cassa e bolletta anno per anno [€] - {cfg(c)} (investimento di {eur(k['CAPEX'])} compreso "
                    "nel cumulato)", ["Anno", "Ricavi vendita", "Premio", "Costi di esercizio", "Flusso impianto",
                                       "Bolletta", "Differenza", "Cumulato"], rr, [1.5, 2.15, 1.95, 2.15, 2.15, 2.0, 2.15, 2.25])
            figura(grafico_flussi_annui(c, os.path.join(dirc, "R11_flussi_annui_e_bolletta.png")),
                   f"Flusso di cassa dell'impianto, bolletta dell'energia e loro differenza, anno per anno - {cfg(c)}")
            par(f"La Figura {pf()} mostra come rientra l'investimento: la linea continua è il guadagno cumulato, quella "
                f"tratteggiata tiene conto del valore del denaro nel tempo. "
                + (f"Il tempo di ritorno è di {_it(k['PbP'], 1)} anni. " if ok_pbp else "")
                + f"Dopo {n_anni} anni, l'impianto "
                + (f"ha restituito l'investimento e generato altri {eur(fl.cumulato_EUR.iloc[-1])}; riportati al valore di "
                   f"oggi sono {eur(k['VAN'])}, il valore attuale netto." if fl.cumulato_EUR.iloc[-1] >= 0 else
                   f"non ha ancora restituito l'investimento: mancano {eur(-fl.cumulato_EUR.iloc[-1])}."))
            figura(c["fig"].get("R6_rientro_investimento"), "Flusso di cassa cumulato dell'impianto, al netto "
                   f"dell'investimento: l'investimento è ripagato quando la linea supera lo zero - {cfg(c)}")

        # ---- superficie
        n_sup = 5
        titolo(f"{num}.{n_sup} Superficie necessaria", 2)
        sup, beta, hs = stima_superficie(c["kwp"], A["lat"])
        if in_aderenza():                                # solo l'ingombro dei moduli, nessun disegno del campo
            testo_s, (int_s, righe_s, larg_s) = superficie_aderenza(sup, c["kwp"])
            batt = "L'area della batteria va aggiunta e dipende da capacità e costruttore." if c["kwh"] > 0 else ""
            par((testo_s if c is C[0] else f"Il calcolo è lo stesso del paragrafo {C[0]['num']}.{n_sup}.")
                + f" La Tabella {pt()} riporta i valori per {_n_parola(len(sup))} potenze di modulo. " + batt)
            tabella(f"Numero di moduli e superficie occupata per {_it(c['kwp'])} kWp", int_s, righe_s, larg_s)
            continue
        dcampo = os.path.join(rel["cartella"], f"campo_{c['kwp']:g}kWp")
        figs_campo = disegna_campo(sup, beta, hs, dcampo) or {}
        if c is C[0]:
            par(f"I moduli sono montati a terra su strutture fisse da {MODULI_IN_ALTEZZA} moduli in "
                f"{'verticale' if str(DISPOSIZIONE_MODULI).lower().startswith('vert') else 'orizzontale'} per "
                f"{MODULI_PER_STRUTTURA} affiancati, inclinate di {beta:g}° verso sud. Il passo tra le file evita "
                "l'ombreggiamento reciproco a mezzogiorno del 21 dicembre, quando il sole è più basso "
                f"({_it(hs, 1)}° sull'orizzonte); al terreno occupato si aggiunge il "
                f"{_it(100 * (FATTORE_AREA_TERRA - 1))}% per viabilità, recinzione, cabine e fasce di rispetto. La "
                f"Tabella {pt()} riporta moduli e superficie per {_n_parola(len(sup))} potenze di modulo"
                + ("; l'area della batteria va aggiunta e dipende da capacità e costruttore." if c["kwh"] > 0 else "."))
        else:
            par(f"Con la stessa metodologia esposta al paragrafo {C[0]['num']}.{n_sup} si ricavano i valori della Tabella {pt()}"
                + ("; l'area della batteria va aggiunta e dipende da capacità e costruttore." if c["kwh"] > 0 else "."))
        rr = [[f"{int(x.potenza_modulo_W)} W", _it(x.numero_moduli), f"{_it(x.strutture)} in {_it(x.file)} file",
               f"{_it(x.larghezza_campo_m)} x {_it(x.profondita_campo_m)} m",
               f"{_it(x.terreno_a_terra_m2)} m² ({_it(x.terreno_a_terra_m2 / 1e4, 2)} ha)"] for x in sup.itertuples()]
        t_sup = tabella(f"Numero di moduli e superficie necessaria per {_it(c['kwp'])} kWp",
                        ["Modulo", "N. moduli", "Strutture", "Ingombro del campo", "Terreno a terra"], rr,
                        [2.2, 2.4, 3.4, 3.6, 4.4])
        if c["kwp"] in campi:
            c0, t0 = campi[c["kwp"]]
            ha = sup.terreno_a_terra_m2.values / 1e4
            i_min, i_max = int(ha.argmin()), int(ha.argmax())
            par(f"La potenza è la stessa della configurazione {c0['n']}, quindi moduli e superficie coincidono con quelli "
                f"della Tabella {t0}: il terreno necessario va da {_it(ha[i_min], 2)} ha con i moduli da "
                f"{int(sup.potenza_modulo_W.iloc[i_min])} W a {_it(ha[i_max], 2)} ha con quelli da "
                f"{int(sup.potenza_modulo_W.iloc[i_max])} W.")
        else:
            campi[c["kwp"]] = (c, t_sup)
        gruppi = {}
        for x in sup.itertuples():
            gruppi.setdefault(round(float(x.passo_file_m), 1), []).append(str(int(x.potenza_modulo_W)))
        voci_p = list(gruppi.items())
        passi = (f"{_it(voci_p[0][0], 1)} m" if len(voci_p) == 1 else
                 f"{_it(voci_p[0][0], 1)} m con i moduli da {_elenco(voci_p[0][1])} W, " + ", ".join(
                     f"{_it(p_, 1)} m con quelli da {_elenco(ws)} W" for p_, ws in voci_p[1:]))
        piante = [(figs_campo.get(f"R9_pianta_campo_{x.potenza_modulo_W}W") or
                   os.path.join(dcampo, f"R9_pianta_campo_{int(x.potenza_modulo_W)}W.png"),
                   f"Pianta del campo da {_it(c['kwp'])} kWp con moduli da {int(x.potenza_modulo_W)} W: "
                   f"{_it(x.numero_moduli)} moduli su {_it(x.strutture)} strutture in {_it(x.file)} file")
                  for x in sup.itertuples()]
        n_p = len(piante)
        par(f"La Figura {pf()} mostra la sezione di due file consecutive: il passo tra le file ({passi}) fa sì che il "
            "raggio di sole più basso dell'anno sfiori il bordo superiore di una fila e arrivi al bordo inferiore della "
            "successiva. " + (f"Le Figure {_elenco([str(pf(2 + j)) for j in range(n_p)])} riportano" if n_p > 1 else
                              f"La Figura {pf(2)} riporta")
            + f" la pianta del campo per le {_n_parola(n_p)} potenze di modulo, con le dimensioni d'ingombro.")
        figura(figs_campo.get("R8_sezione_file") or os.path.join(dcampo, "R8_sezione_file.png"),
               f"Sezione di due file consecutive e passo tra le file per le {_n_parola(n_p)} potenze di modulo - "
               f"{_it(c['kwp'])} kWp")
        for j in range(0, n_p, 2):
            if j + 1 < n_p:
                figure_affiancate(piante[j:j + 2])
            else:
                figura(*piante[j], frazione=0.44)

    # ============================================================== CONFRONTO E CONCLUSIONI
    num = 4 + nC
    titolo(f"{num}. Confronto tra le {parola} configurazioni e conclusioni" if nC > 1 else f"{num}. Conclusioni",
           pagina=True)
    if nC > 1:
        par(f"La Tabella {pt()} e la Figura {pf()} mettono a confronto le {parola} configurazioni (valori medi sui "
            f"{n_anni} anni).")
        voci = [("Investimento", lambda c: eur(c["k"]["CAPEX"])),
                ("Copertura dei consumi", lambda c: pc(c["k"]["autosufficienza_pct"])),
                ("Produzione [MWh/anno]", lambda c: _it(c["fl"].produzione_kWh.mean() / 1000, 1)),
                ("Energia condivisa [MWh/anno]", lambda c: _it(c["fl"].energia_condivisa_kWh.mean() / 1000, 1)),
                ("Flusso di cassa dell'impianto [€/anno]", lambda c: _it(c["fl"].flusso_EUR.mean())),
                ("Bolletta dell'energia [€/anno]", lambda c: _it(c["fl"].bolletta_EUR.mean())),
                ("Differenza impianto - bolletta [€/anno]", lambda c: _it(c["fl"].differenza_EUR.mean())),
                ("Tempo di ritorno [anni]", lambda c: _it(c["k"]["PbP"], 1) if not np.isnan(c["k"]["PbP"]) else "-"),
                (f"Valore attuale netto a {n_anni} anni", lambda c: eur(c["k"]["VAN"]))]
        if MUTUI:
            sal = lambda c: c["fl"].differenza_EUR.values - c["mutuo"]["rate"]
            voci[7:7] = [("Mutuo applicato", lambda c: eur(c["mutuo"]["capitale"])),
                         ("Rate del mutuo [€/anno]", lambda c: _it(c["mutuo"]["rate"][0])),
                         ("Saldo durante il mutuo [€/anno]", lambda c: _it(sal(c)[:c["mutuo"]["anni"]].mean())),
                         ("Saldo dopo il mutuo [€/anno]", lambda c: _it(sal(c)[c["mutuo"]["anni"]:].mean())
                          if c["mutuo"]["anni"] < n_anni else "-")]
        lc = min(3.5, 11.0 / nC)
        tabella(f"Confronto tra le {parola} configurazioni (valori medi sui {n_anni} anni)",
                ["Grandezza"] + [f"Config. {c['n']}\n{cfg(c)}" for c in C], [[x] + [f(c) for c in C] for x, f in voci],
                [16.6 - lc * nC] + [lc] * nC)
        figura(FG.get("G4_confronto"), f"Confronto tra le {parola} configurazioni")
        pbp = min(C, key=lambda c: c["k"]["PbP"] if not np.isnan(c["k"]["PbP"]) else 1e9)
        copm = max(C, key=lambda c: c["k"]["autosufficienza_pct"])
        vv = sorted(C, key=lambda c: -c["k"]["VAN"])
        con = [f"La configurazione {copm['n']} ({cfg(copm)}) copre la quota più alta dei consumi, con il "
               f"{pc(copm['k']['autosufficienza_pct'])} in media sui {n_anni} anni."]
        if vv[0]["k"]["VAN"] > 0 and (vv[0]["k"]["VAN"] - vv[1]["k"]["VAN"]) / vv[0]["k"]["VAN"] < 0.03:
            c_a, c_b = sorted(vv[:2], key=lambda c: c["n"])
            con.append(f"Le configurazioni {c_a['n']} e {c_b['n']} hanno in pratica lo stesso valore attuale netto "
                       f"({eur(c_a['k']['VAN'])} e {eur(c_b['k']['VAN'])}, una differenza di circa "
                       f"{pc((vv[0]['k']['VAN'] - vv[1]['k']['VAN']) / vv[0]['k']['VAN'], 0)}): "
                       + (f"l'ordine tra le due dipende dall'ipotesi di costi di esercizio uguali "
                          f"({eur(OPEX_FISSO_EUR_ANNO)} nel primo anno) e si invertirebbe se la manutenzione della "
                          "batteria più grande costasse di più." if OPEX_FISSO_EUR_ANNO and vv[0]["kwh"] > vv[1]["kwh"]
                          else "piccole variazioni delle ipotesi di costo possono invertirne l'ordine."))
        elif vv[0] is copm:
            con[0] = con[0][:-1] + f", ed è anche quella con il valore attuale netto più alto ({eur(vv[0]['k']['VAN'])})."
        else:
            con.append(f"La configurazione {vv[0]['n']} ({cfg(vv[0])}) ha il valore attuale netto più alto, "
                       f"{eur(vv[0]['k']['VAN'])}.")
        if not np.isnan(pbp["k"]["PbP"]):
            con.append(f"La configurazione {pbp['n']} ({cfg(pbp)}) ha il tempo di ritorno più breve, "
                       f"{_it(pbp['k']['PbP'], 1)} anni.")
        par(" ".join(con))

        def varia(a, b):
            return (f"costa {eur(b['k']['CAPEX'] - a['k']['CAPEX'])} in più, aumenta la copertura dei consumi di "
                    f"{_it(100 * (b['k']['autosufficienza_pct'] - a['k']['autosufficienza_pct']), 1)} punti percentuali "
                    f"e {'aumenta' if b['k']['VAN'] >= a['k']['VAN'] else 'riduce'} il valore attuale netto di "
                    f"{eur(abs(b['k']['VAN'] - a['k']['VAN']))}; il tempo di ritorno passa da {_it(a['k']['PbP'], 1)} a "
                    f"{_it(b['k']['PbP'], 1)} anni.")
        for a, b in [(x, y) for x in C for y in C if x["kwp"] == y["kwp"] and x["kwh"] < y["kwh"]]:
            par(f"A parità di fotovoltaico ({_it(a['kwp'])} kWp), passare da {_it(a['kwh'])} a {_it(b['kwh'])} kWh di "
                "batteria " + varia(a, b))
        for a, b in [(x, y) for x in C for y in C if x["kwh"] == y["kwh"] and x["kwp"] < y["kwp"]]:
            par(f"A parità di batteria ({_it(a['kwh'])} kWh), passare da {_it(a['kwp'])} a {_it(b['kwp'])} kWp di "
                "fotovoltaico " + varia(a, b))
    righe_cassa = []
    for c in C:
        fl = c["fl"]
        d1, dm = fl.differenza_EUR.iloc[0], fl.differenza_EUR.mean()
        righe_cassa.append((f"con la configurazione {c['n']} " if nC > 1 else "")
                           + f"i ricavi dell'impianto coprono il {pc(fl.flusso_EUR.mean() / fl.bolletta_EUR.mean(), 0)} "
                           f"della bolletta in media ({'avanzano' if dm >= 0 else 'restano da pagare'} {eur(abs(dm))} "
                           f"all'anno; nel primo anno {'avanzano' if d1 >= 0 else 'restano da pagare'} {eur(abs(d1))})")
    cala = all(c["fl"].differenza_EUR.iloc[-1] < c["fl"].differenza_EUR.iloc[0] for c in C)
    par("Quanto alla cassa del committente, che senza impianto pagherebbe per intero una bolletta stimata in "
        f"{eur(C[0]['fl'].bolletta_EUR.iloc[0])} nel primo anno e {eur(C[0]['fl'].bolletta_EUR.mean())} all'anno in "
        "media: " + "; ".join(righe_cassa) + ". "
        + ("Negli anni la differenza si riduce, perché la bolletta cresce con i prezzi dell'energia mentre il premio "
           "sull'energia condivisa resta fisso e la produzione cala lentamente. " if cala and VARIAZIONE_PREZZO_ACQUISTO
           else "")
        + ("" if MUTUI else "La rata dell'eventuale finanziamento si aggiungerà come uscita negli anni di rimborso e sarà "
           "valutata quando ne saranno note le condizioni."))
    if MUTUI:
        vm = []
        for c in C:
            mu, fl = c["mutuo"], c["fl"]
            q = mu["anni"]
            d_ = fl.flusso_EUR.values[:q].mean() - mu["rate"][:q].mean()
            vm.append((f"con la configurazione {c['n']} " if nC > 1 else "")
                      + f"({eur(mu['rate'][0])} di rate all'anno) " + (f"l'impianto paga il mutuo e avanzano {eur(d_)} all'anno"
                         if d_ >= 0 else f"mancano {eur(-d_)} all'anno"))
        par("Considerando anche il mutuo, negli anni di rimborso, in media: " + "; ".join(vm) + ". Finito il mutuo, tutto il "
            "flusso dell'impianto va a ridurre la bolletta.")

    # ============================================================== IPERAMMORTAMENTO
    if IPERAMMORTAMENTO:
        I = iperammortamento(C, fabb_anno, prod_media)
        R = I["righe"]
        lett = "b" if I["col"] == 1 else "c"
        kmax = math.floor(I["kwp_max"] / 10) * 10
        split = [x for x in R if not x["intero"]]
        par((f"Le {parola} configurazioni possono" if nC > 1 else "La configurazione può") + " inoltre beneficiare "
            + ("in parte " if split else "") + f"dell'iperammortamento (capitolo {num + 1})"
            + (f": con i consumi attuali si possono agevolare al massimo circa {_it(kmax)} kWp di fotovoltaico, insieme "
               "alla batteria, ad esempio dividendo il campo in due sezioni" if split else "") + ". Il risparmio "
            "d'imposta che ne deriva non è compreso nei risultati economici riportati sopra.")

        titolo(f"{num + 1}. Possibile accesso all'iperammortamento")
        titolo(f"{num + 1}.1 La misura", 2)
        par("La Legge di Bilancio 2026 (legge 199/2025, articolo 1, commi 427-436) ha introdotto l'iperammortamento: per "
            "gli investimenti in beni strumentali nuovi effettuati dal 1° gennaio 2026 al 30 settembre 2028, il costo del "
            "bene è maggiorato ai fini del calcolo degli ammortamenti fiscali. Tra i beni ammessi rientrano gli impianti "
            "per l'autoproduzione di energia da fonti rinnovabili destinata all'autoconsumo, anche a distanza, compresi "
            "i sistemi di accumulo. Le regole operative sono fissate dal decreto interministeriale MIMIT-MEF del 7 "
            "maggio 2026, il cui articolo 8 riguarda proprio gli impianti da fonti rinnovabili.")
        par("Per la parte di investimento fino a 2,5 milioni di euro la maggiorazione è del 180%. In pratica l'impresa, "
            "oltre al costo dell'impianto, deduce dal reddito un ulteriore 180% del costo agevolabile: con l'IRES al "
            f"{_num(IPER_ALIQUOTA_IRES * 100, 0, 1)}% il risparmio d'imposta vale il "
            f"{_num(180 * IPER_ALIQUOTA_IRES, 0, 1)}% del costo agevolabile. Il beneficio vale solo ai fini delle imposte "
            "sui redditi, si recupera negli anni dell'ammortamento fiscale dell'impianto e richiede che l'impresa abbia "
            "un reddito imponibile sufficiente.")
        titolo(f"{num + 1}.2 I requisiti dell'articolo 8", 2)
        punto("moduli, inverter e strutture (gruppi di generazione), trasformatori e misuratori, servizi ausiliari e "
              "sistemi di accumulo asserviti all'impianto. La batteria è agevolabile solo insieme al nuovo impianto "
              "fotovoltaico a cui è collegata, non da sola;", "Beni ammessi: ")
        punto("nell'autoconsumo a distanza (articolo 30, comma 1, lettera a), numero 2, del d.lgs. 199/2021) è "
              "sufficiente che l'impianto si trovi nella stessa zona di mercato delle utenze "
              f"({ZONA_MERCATO}), da verificare per tutti i punti di prelievo;", "Ubicazione: ")
        punto("sono ammessi solo i moduli iscritti nel registro ENEA alle lettere b) e c) dell'articolo 12 del "
              "decreto-legge 181/2023: celle prodotte nell'Unione europea con efficienza di cella almeno del 23,5% "
              "(lettera b), oppure celle bifacciali a eterogiunzione o tandem prodotte nell'Unione europea con "
              "efficienza di cella almeno del 24% (lettera c). "
              + (IPER_NOTA_MODULI.strip() + " " if IPER_NOTA_MODULI else "") + "Il vincolo non riguarda inverter e "
              "batteria;", "Moduli fotovoltaici: ")
        punto("la producibilità massima attesa dell'impianto non può superare il 105% del fabbisogno energetico della "
              "struttura produttiva, calcolato sui consumi medi annui dell'esercizio precedente; secondo l'Allegato 1 al "
              "decreto, nel fabbisogno rientrano anche gli eventuali consumi termici (ad esempio gas o gasolio) "
              "convertiti in energia elettrica equivalente;", "Dimensionamento: ")
        fasce = sorted({_iper_fascia(IPER_MASSIMALI_FV, x["sez"]) for x in R}, key=lambda f: f[0])
        inizio = lambda f: ([0] + [x[0] for x in IPER_MASSIMALI_FV])[IPER_MASSIMALI_FV.index(f)]
        fascia_t = lambda f: f"tra {_it(inizio(f))} e {_it(f[0])} kW" if f[0] < 1e11 else f"oltre {_it(inizio(f))} kW"
        alfe = sorted({x["alfa"] for x in R})
        alfe_t = _elenco([_num(a_, 1, 1) for a_ in alfe], "o")
        testo_f = (f"per il fotovoltaico {fascia_t(fasce[0])} con moduli di lettera {lett}) il costo agevolabile è al "
                   f"massimo di {_it(fasce[0][I['col']])} €/kW" if len(fasce) == 1 else
                   f"per il fotovoltaico con moduli di lettera {lett}) il costo agevolabile "
                   + _elenco([f"{fascia_t(f)} è al massimo di {_it(f[I['col']])} €/kW" for f in fasce]))
        punto(f"{testo_f}; il costo agevolabile "
              f"della batteria non può superare {alfe_t} volte quello del fotovoltaico (coefficiente α). La parte di "
              "spesa che eccede questi limiti non è maggiorata;", "Costi massimi (Allegato 1): ")
        punto("perizia tecnica asseverata di un ingegnere o perito industriale iscritto all'albo (o di un ente di "
              "certificazione accreditato), che attesta le caratteristiche dell'impianto e il rispetto dell'articolo 8, "
              "e certificazione contabile di un revisore legale delle spese sostenute. Al GSE vanno inviate la "
              "comunicazione preventiva, la comunicazione di conferma entro 60 giorni dall'esito positivo (con il "
              "pagamento di almeno il 20% del costo come acconto) e la comunicazione di completamento entro il 15 "
              "novembre 2028.", "Adempimenti: ")

        titolo(f"{num + 1}.3 Cosa comporta per il committente", 2)
        marg = (f", ma il margine della sezione agevolata ({pc(split[0]['prod_sez'] / fabb_anno, 0)} dei consumi contro "
                "il limite del 105%) lascia spazio a eventuali scostamenti" if split else "")
        uniche = sorted({x["c"]["kwp"] for x in R}, reverse=True)
        par(("Il vincolo più stringente è il dimensionamento. " if split else "")
            + "Non essendo ancora disponibile un esercizio completo di riferimento, il fabbisogno è assunto pari ai "
              "consumi misurati dal "
            f"{st.index[0]:%d/%m/%Y} al {st.index[-1]:%d/%m/%Y}; il valore andrà confermato sull'esercizio precedente "
            f"all'investimento{marg}. Con i consumi misurati ({mwh(fabb_anno)} all'anno) il limite del 105% corrisponde a "
            f"una producibilità di {mwh(I['lim'])} all'anno, cioè a circa {_it(kmax)} kWp di fotovoltaico con la "
            f"producibilità del sito ({_it(prod_media)} kWh/kWp). Per la verifica si usa la producibilità attesa stimata "
            "con PVGIS, più alta e quindi più prudente della produzione simulata nei capitoli precedenti, che tiene conto "
            "anche del calo di resa dei moduli"
            + (" e della potenza ridotta dell'inverter. " if RAPPORTO_AC_DC and RAPPORTO_AC_DC < 1 else ". ")
            + (f"Nessuna delle {parola} configurazioni, presa per intero, lo rispetta: " if len(split) == nC and nC > 1
               else "")
            + "; ".join(f"{_it(p_)} kWp producono circa {mwh(prod_media * p_, 0)} all'anno "
                        f"({pc(prod_media * p_ / fabb_anno, 0)} dei consumi)" for p_ in uniche) + ".")
        con_b = [x for x in R if x["c"]["kwh"] > 0]
        sopra = [x for x in R if x["fv_sez"] > x["fv_max"]]
        ekwp_u = {}
        for x in R:
            ekwp_u.setdefault(x["c"]["kwp"], x["ekwp"])
        testo = ""
        if con_b:
            kwh_u = sorted({x["c"]["kwh"] for x in con_b}, reverse=True)
            tutte = all(x["c"]["k"]["CAPEX_BESS"] <= x["b_max"] for x in con_b)
            testo += (("La batteria, invece, rientra senza difficoltà: " if tutte else "Per la batteria: ")
                      + f"il suo costo agevolabile può arrivare a {alfe_t} volte quello del fotovoltaico agevolato, e "
                      + ("sia " + " sia ".join(f"{_it(x)} kWh" for x in kwh_u) if len(kwh_u) > 1 else f"{_it(kwh_u[0])} kWh")
                      + (" costano meno di questa soglia. " if tutte else ": la parte oltre la soglia non è maggiorata. "))
        mass_t = f" di {_it(fasce[0][I['col']])} €/kW" if len(fasce) == 1 else ""
        testo += (("Anche il costo del fotovoltaico rientra nel" if not sopra else "Il costo del fotovoltaico va confrontato con il")
                  + f" massimale{mass_t} previsto per i moduli di lettera {lett}): "
                  + _elenco([f"{_it(e_)} €/kWp per {'l' + chr(39) + 'impianto' if j == 0 else 'quello'} da {_it(p_)} kWp"
                             for j, (p_, e_) in enumerate(ekwp_u.items())]) + ". "
                  + "".join(f"Nella configurazione {x['c']['n']} il costo supera il massimale e la parte eccedente "
                            f"({eur(x['fv_sez'] - x['fv_max'])}) non è maggiorata. " for x in sopra)
                  + f"I costi usati in questa relazione non tengono però conto del maggior prezzo dei moduli di lettera "
                  f"{lett}), che va chiesto al fornitore.")
        par(testo)

        sezioni = sorted({x["sez"] for x in split})
        sez_t = _elenco([_it(s_) for s_ in sezioni])
        titolo(f"{num + 1}.4 " + ((f"Le {parola} configurazioni" if nC > 1 else "La configurazione")
                                  + f" con una sezione agevolata da {sez_t} kWp" if split else
                                  "Beneficio fiscale per configurazione"), 2)
        if split:
            gr = {}
            for x in split:
                gr.setdefault(x["kwp_no"], []).append(str(x["c"]["n"]))
            fuori = ", ".join(f"{_it(kw)} kWp nell" + (f"e configurazioni {_elenco(ns)}" if len(ns) > 1 else f"a configurazione {ns[0]}")
                              for kw, ns in gr.items())
            par((f"Per tutte e {parola} le configurazioni il ragionamento è lo stesso: " if len(split) == nC and nC > 1
                 else "") + f"il fotovoltaico si divide in due sezioni, distinte per inverter e misura. La prima, da "
                f"{sez_t} kWp, insieme a tutta la batteria, va in iperammortamento; la seconda ({fuori}) resta fuori. La "
                f"sezione agevolata produce circa {mwh(split[0]['prod_sez'], 0)} all'anno, il "
                f"{pc(split[0]['prod_sez'] / fabb_anno, 0)} dei consumi, entro il limite del 105%. "
                + "".join(f"La configurazione {x['c']['n']} rispetta il limite anche per intero e va in "
                          "iperammortamento senza divisioni. " for x in R if x["intero"])
                + f"La Tabella {pt()} riporta il calcolo.")
        else:
            par(f"Tutte le configurazioni rispettano il limite per intero. La Tabella {pt()} riporta il calcolo.")
        righe = [
            [f"A) Fotovoltaico agevolato ({sez_t} kWp)" if len(sezioni) == 1 and not any(x["intero"] for x in R)
             else "A) Fotovoltaico agevolato"]
            + [f"{eur(x['fv_sez'])}\n({_it(x['ekwp'])} €/kWp)" if len(sezioni) == 1 and not any(x["intero"] for x in R)
               else f"{eur(x['fv_sez'])}\n({_it(x['sez'])} kWp, {_it(x['ekwp'])} €/kWp)" for x in R],
            [f"Massimale fotovoltaico ({_it(fasce[0][I['col']])} €/kWp, lettera {lett})" if len(fasce) == 1
             else f"Massimale fotovoltaico (lettera {lett})"] + [eur(x["fv_max"]) for x in R],
            ["Fotovoltaico agevolabile"] + [eur(x["fv_ag"]) for x in R],
            ["B) Batteria"] + [f"{eur(x['c']['k']['CAPEX_BESS'])}\n({_it(x['c']['kwh'])} kWh)" for x in R],
            [f"Massimale batteria ({alfe_t} x fotovoltaico agevolabile)" if len(alfe) == 1
             else "Massimale batteria (α x fotovoltaico agevolabile)"] + [eur(x["b_max"]) for x in R],
            ["Costo agevolabile totale (A+B)"] + [eur(x["ag"]) for x in R],
            ["Maggiorazione del 180% (deduzione aggiuntiva dal reddito)" if max(x["ag"] for x in R) <= IPER_SCAGLIONI[0][0]
             else "Maggiorazione (deduzione aggiuntiva dal reddito)"] + [eur(x["magg"]) for x in R],
            [f"Risparmio IRES ({_num(IPER_ALIQUOTA_IRES * 100, 0, 1)}%), negli anni di ammortamento"]
            + [eur(x["risp"]) for x in R],
            ["Fotovoltaico non agevolato"] + [f"{eur(x['fv_no'])}\n({_it(x['kwp_no'])} kWp)" if x["kwp_no"] > 0 else "-"
                                              for x in R],
            ["Investimento totale"] + [eur(x["c"]["k"]["CAPEX"]) for x in R],
            ["Investimento al netto del risparmio IRES"] + [eur(x["c"]["k"]["CAPEX"] - x["risp"]) for x in R],
            ["Risparmio rispetto all'investimento totale"] + [pc(x["risp"] / x["c"]["k"]["CAPEX"], 0) for x in R]]
        lc = min(3.4, 11.0 / nC)
        tabella(("Iperammortamento " + (f"delle {parola} configurazioni" if nC > 1 else "della configurazione")
                 + (f" con una sezione agevolata da {sez_t} kWp" if split else "")),
                ["Voce"] + [f"Config. {x['c']['n']}\n{cfg(x['c'])}" for x in R], righe, [16.6 - lc * nC] + [lc] * nC)
        rs = [x["risp"] for x in R]
        par((f"Il risparmio d'imposta va da circa {eur(round(min(rs), -3))} a circa {eur(round(max(rs), -3))}. "
             if nC > 1 and round(min(rs), -3) != round(max(rs), -3) else
             f"Il risparmio d'imposta è di circa {eur(round(max(rs), -3))}. ")
            + "È un risparmio fiscale: riduce le imposte che il committente paga negli anni di ammortamento, ma non cambia "
            "i flussi di cassa dell'impianto (vendita dell'energia, premio sull'energia condivisa e costi di esercizio). "
            "Per questo flussi di cassa, tempo di ritorno e valore attuale netto dei capitoli precedenti restano quelli "
            "riportati, e il risparmio fiscale si aggiunge a essi.")
        titolo(f"{num + 1}.5 Limiti e verifiche", 2)
        punto(f"i moduli {'della sezione agevolata ' if split else ''}devono essere di lettera {lett}) del registro ENEA ("
              + ("celle prodotte nell'Unione europea, efficienza di cella almeno del 23,5%" if lett == "b" else
                 "celle bifacciali a eterogiunzione o tandem prodotte nell'Unione europea, efficienza di cella almeno "
                 "del 24%") + "). Sono prodotti da pochissimi fornitori, costano più dei moduli considerati in questa "
              "relazione e la disponibilità va verificata;", "Moduli: ")
        if split:
            punto("le due sezioni devono essere distinte e documentabili (inverter e misura propri), e la perizia "
                  "asseverata deve confermare che la batteria è asservita e proporzionata alla sezione agevolata;",
                  "Sezioni e batteria: ")
        punto("la compatibilità dell'iperammortamento con il premio sull'energia condivisa non è chiarita in modo "
              "espresso dalle norme e va verificata con il GSE e con il consulente fiscale;",
              "Premio sull'energia condivisa: ")
        punto("il beneficio si ottiene solo se il committente ha reddito imponibile sufficiente negli anni di "
              "ammortamento;", "Capienza fiscale: ")
        punto(f"i tempi di consegna del materiale, in particolare dei moduli di lettera {lett}), prodotti da pochi "
              "fornitori, sono molto lunghi e vanno confrontati con le scadenze della misura: lavori conclusi entro il 30 "
              "settembre 2028 e comunicazione di completamento entro il 15 novembre 2028.", "Tempi di consegna: ")
        rel["iper"] = I

    global _MARGINI_RELAZIONE
    _MARGINI_RELAZIONE = (1.5, 1.25, 2.0)                # come la relazione inviata al Falconiere (rev1 del 15/12)
    try:
        _scrivi_docx(blocchi, path)
    finally:
        _MARGINI_RELAZIONE = None
    print(f"   Relazione per configurazioni: {path} ({NF[0]} figure, {NT[0]} tabelle)")
    return path


# #####################################################################################
#  14. SUPERFICIE NECESSARIA ED EMISSIONI EVITATE
# #####################################################################################
# Superficie: per ogni potenza di modulo in POTENZE_MODULI si calcola il numero di moduli per la potenza FV indicata.
#   - a terra: file di MODULI_IN_ALTEZZA moduli in verticale, inclinate come la prima falda; il passo tra le file
#     (DISTANZA_FILE_M o, se None, quello che evita l'ombreggiamento a mezzogiorno del 21 dicembre:
#     passo = L x (cos(tilt) + sin(tilt) / tan(h)), con h = 90° - latitudine - 23,44° e L = lunghezza della fila)
#     moltiplicato per la larghezza dei moduli dà l'area occupata, maggiorata di FATTORE_AREA_TERRA
#   - in aderenza (MONTAGGIO = 'building'): solo l'ingombro dei moduli, con GIOCO_MODULI_M tra un modulo e l'altro;
#     nessun disegno del campo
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
                          superficie_aderenza_m2=n * (lung + GIOCO_MODULI_M) * (larg + GIOCO_MODULI_M)))
    return pd.DataFrame(righe), beta, h


def in_aderenza():
    """True se i moduli sono in aderenza alla copertura: nessuna struttura a terra, quindi nessun disegno del campo."""
    return str(MONTAGGIO).strip().lower() == "building"


def superficie_aderenza(sup, kwp):
    """Testo e tabella (intestazioni, righe, larghezze) dell'ingombro dei moduli in aderenza, per le relazioni."""
    testo = ("I moduli sono installati in aderenza alla copertura, con la stessa inclinazione della falda. La superficie "
             f"occupata è quindi l'ingombro dei moduli, con {_num(GIOCO_MODULI_M * 100, 0, 1)} cm di spazio tra un modulo e quelli "
             "vicini su tutti i lati. Non sono compresi i bordi della copertura, i passaggi per la manutenzione e gli spazi "
             "persi per camini, lucernari o altri ostacoli.")
    righe = [[f"{int(x.potenza_modulo_W)} W", f"{x.dimensioni_m.replace('.', ',')} m", _it(x.numero_moduli),
              f"{_it(x.potenza_installata_kWp, 1)} kWp", f"{_it(x.superficie_aderenza_m2)} m²"] for x in sup.itertuples()]
    return testo, (["Modulo", "Dimensioni", "N. moduli", "Potenza installata", "Superficie occupata"], righe,
                   [2.4, 3.8, 2.6, 3.4, 3.8])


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
    def pianta(a, x):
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

    fig, ax = plt.subplots(len(sup), 1, figsize=(10, 4.3 * len(sup)))
    for a, x in zip(np.atleast_1d(ax), sup.itertuples()):
        pianta(a, x)
    fig.tight_layout()
    f = os.path.join(cartella, "R9_pianta_campo.png")
    fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    out["R9_pianta_campo"] = f
    for x in sup.itertuples():                                        # una pianta per ogni potenza di modulo
        fig, a = plt.subplots(figsize=(10, 4.3))
        pianta(a, x)
        fig.tight_layout()
        f = os.path.join(cartella, f"R9_pianta_campo_{x.potenza_modulo_W}W.png")
        fig.savefig(f, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)
        out[f"R9_pianta_campo_{x.potenza_modulo_W}W"] = f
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
    global CAPEX_BESS_CURVA_AC, CAPEX_BESS_CURVA_DC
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
            c_att = eur_kwh_bess(cap)
            curve = CAPEX_BESS_CURVA_AC, CAPEX_BESS_CURVA_DC
            try:                                    # stesso calcolo con l'accumulo a costo nullo (€/kWh = 0)
                CAPEX_BESS_CURVA_AC = CAPEX_BESS_CURVA_DC = [(1, 0.0), (2, 0.0)]
                d_van0 = valuta(r20)[0]["VAN"] - j0["VAN"]
            finally:
                CAPEX_BESS_CURVA_AC, CAPEX_BESS_CURVA_DC = curve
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
                           f"{_it(soglie.max())} €/kWh (oggi {_it(eur_kwh_bess(tab.loc[soglie.idxmax(), 'capacita_kWh']))} €/kWh)."
                           if len(soglie) else ""))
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
        righe += [["Sistema di accumulo", f"{_it(det[1])} kWh x {_it(eur_kwh_bess(det[1]))} €/kWh",
                   eur(det[1] * eur_kwh_bess(det[1]))],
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


def analizza(sc, fv_list, bess_list, titolo, cartella, coppie=None):
    """Griglia FV x BESS, ottimo, matrici e grafici di uno scenario (20 anni o anno cliente). Con coppie =
    [(kWp, kWh), ...] si simulano solo quelle configurazioni: niente griglia, matrici, frontiera e vincoli."""
    if coppie:
        print(f"\n[6] {titolo.upper()}: {len(coppie)} configurazioni singole: "
              + ", ".join(f"{p:g} kWp + {e:g} kWh" for p, e in coppie))
    else:
        print(f"\n[6] {titolo.upper()}: {len(fv_list)} taglie FV ({fv_list[0]}-{fv_list[-1]} kWp) x {len(bess_list)} "
              f"capacità BESS ({bess_list[0]}-{bess_list[-1]} kWh) = {len(fv_list) * len(bess_list)} configurazioni "
              f"(BESS in {ACCOPPIAMENTO_BESS}, inverter = {RAPPORTO_AC_DC or 1.0:g} x kWp)")
    extra = [c for ab in CONFRONTI for c in ab] + ([CONFIGURAZIONE_DA_ANALIZZARE] if CONFIGURAZIONE_DA_ANALIZZARE else [])
    if GENERA_RELAZIONE:                                 # configurazioni indicate a mano per la relazione (anche fuori griglia)
        extra += [v for v in map(_voce_relazione, list(RELAZIONE_CONFRONTO or []) + list(RELAZIONE_DETTAGLIO or []))
                  if isinstance(v, tuple)]
    if not CON_BESS:
        extra = [(p, 0) for p, _ in extra]
    configurazioni = list(dict.fromkeys(list(coppie) if coppie else [(p, e) for p in fv_list for e in bess_list] + extra))
    risultati, t1 = {}, time.time()
    for i, (p, e) in enumerate(configurazioni, 1):
        risultati[(p, e)] = valuta(simula(sc, p, e))[0]
        if i % max(1, len(configurazioni) // 5) == 0 or i == len(configurazioni):
            print(f"   {i:>4}/{len(configurazioni)} ({time.time() - t1:.0f} s)")
    riepilogo = pd.DataFrame(risultati.values())
    g = riepilogo if coppie else riepilogo[riepilogo.FV_kWp.isin(fv_list) & riepilogo.BESS_kWh.isin(bess_list)]
    g = g.reset_index(drop=True)

    ottimo, criteri, frontiera, g = scegli_ottimo(g, con_vincoli=not coppie)
    extra_g = ["FV_kWp", "BESS_kWh", "entro_budget", "ammissibile", "frontiera"] + [c for c in g.columns if c.startswith("punteggio_")]
    riepilogo = riepilogo.merge(g[extra_g], on=["FV_kWp", "BESS_kWh"], how="left")
    if not coppie:
        print(f"   Configurazioni ottime ({int(g.ammissibile.sum())}/{len(g)} ammissibili con VAN >= {VAN_MINIMO_EUR:,.0f} € "
              f"e payback <= {PBP_MAX_ANNI} anni" + (f" e CAPEX <= {_it(BUDGET_CLIENTE_EUR)} €" if BUDGET_CLIENTE_EUR else "")
              + f"; {int(g.frontiera.sum())} sulla frontiera efficiente)")
        for _, c in criteri.iterrows():
            print(f"   {c.criterio:<16}{c.scelto:<3} FV {c.FV_kWp:>5g} kWp + BESS {c.BESS_kWh:>4g} kWh | CAPEX {c.CAPEX / 1e3:5.0f} k€ | "
                  f"autosuff. {c.autosufficienza_pct:5.1%} | VAN {c.VAN / 1e3:5.0f} k€ | PbP {c.PbP:4.1f} | "
                  f"imm. non cond. {c.immissione_MWh:6.1f} MWh | {c.come_e_scelta}")

    bordo = [n for n, v, lista in [("FV", ottimo[0], fv_list), ("BESS", ottimo[1], bess_list)]
             if not coppie and len(lista) > 1 and v in (min(lista), max(lista))]
    if bordo:
        print(f"   ! La configurazione proposta è al limite della griglia ({' e '.join(bordo)}): conviene estendere "
              "l'intervallo in 1.5 per verificare che l'ottimo non sia fuori dalla griglia.")
    dettaglio = CONFIGURAZIONE_DA_ANALIZZARE or ottimo
    if coppie and tuple(dettaglio) not in configurazioni:
        dettaglio = ottimo
    if not CON_BESS:
        dettaglio = (dettaglio[0], 0)
    r = simula(sc, *dettaglio)
    kpi, fl = valuta(r)
    print(f"   Dettaglio: FV {dettaglio[0]:g} kWp + BESS {dettaglio[1]:g} kWh | autoconsumo {kpi['autoconsumo_pct']:.1%} | "
          f"autosufficienza {kpi['autosufficienza_pct']:.1%} | VAN {kpi['VAN'] / 1e3:.0f} k€ | PbP {kpi['PbP']:.1f} anni")
    pn, pg, dim_bess = analisi_consumi_notturni(sc, dettaglio[0])
    matrici = {} if coppie else matrici_risultati(g)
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


# #####################################################################################
#  15 bis. SOLA PRODUCIBILITÀ (SOLO_PRODUCIBILITA = True)
# #####################################################################################
# Producibilità PVGIS di ogni sezione dell'impianto e del totale: media degli anni meteo disponibili, mese per mese, con
# l'anno peggiore e il migliore, e produzione anno per anno con il calo di resa dei moduli. Non servono consumi né prezzi.
# La media è quella dei moduli nuovi, senza limiti di potenza dell'inverter; le perdite sono PERDITE_SISTEMA_PCT.

def _esposizione(az):
    az = float(az)
    nomi = {0: "sud", -90: "est", 90: "ovest", 180: "nord", -180: "nord", -45: "sud-est", 45: "sud-ovest",
            -135: "nord-est", 135: "nord-ovest"}
    return nomi.get(az) or f"{_it(abs(az))}° da sud verso {'ovest' if az > 0 else 'est'}"


def calcola_producibilita():
    """Calcola e scrive producibilita.json (per l'app), Excel, grafici e una breve relazione Word."""
    global FALDE
    t0 = time.time()
    sez = [dict(f, quota=float(f["kwp"])) for f in FALDE if float(f.get("kwp") or 0) > 0]
    if not sez:
        sys.exit("   STOP: SOLO_PRODUCIBILITA richiede la potenza di ogni sezione: FALDE = [dict(nome=..., kwp=..., "
                 "inclinazione=..., azimut=...)].")
    FALDE = sez
    prepara_cartella_lancio()
    lat, lon, sito = trova_sito()
    per_falda = []
    produzione_per_kwp(lat, lon, per_falda)
    mese = np.repeat(np.arange(12), [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31])
    anni = sorted(set.intersection(*[set(a) for _, a in per_falda]))
    # energia [kWh] per sezione x anno meteo x mese
    E = np.array([[np.bincount(mese, weights=a[y].sum(axis=1) * DT, minlength=12) * f["kwp"] for y in anni]
                  for f, a in per_falda])
    kwp = np.array([f["kwp"] for f, _ in per_falda])
    nomi = [f["nome"] for f, _ in per_falda] + ["Totale impianto"]
    E = np.concatenate([E, E.sum(axis=0, keepdims=True)])
    kwp = np.append(kwp, kwp.sum())
    mensile, annua = E.mean(axis=1), E.sum(axis=2)
    media = annua.mean(axis=1)
    resa = 1 - DEGRADO_FV_PRIMO_ANNO - DEGRADO_FV_ANNUO * np.arange(VITA_UTILE)
    esp = [(f["inclinazione"], f["azimut"]) for f, _ in per_falda] + [(None, None)]
    righe = [dict(nome=n, kwp=float(p), inclinazione=i, azimut=z, kwh_anno=float(m), kwh_kwp=float(m / p),
                  quota=float(m / media[-1]), minimo=float(a.min()), anno_minimo=int(anni[int(a.argmin())]),
                  massimo=float(a.max()), anno_massimo=int(anni[int(a.argmax())]), mensile=[float(x) for x in me])
             for n, p, (i, z), m, a, me in zip(nomi, kwp, esp, media, annua, mensile)]
    print("\n[6] PRODUCIBILITÀ")
    for r in righe:
        print(f"   {r['nome']:<24}{r['kwp']:>9,.2f} kWp {r['kwh_anno']:>12,.0f} kWh/anno {r['kwh_kwp']:>7,.0f} kWh/kWp")
    json.dump(dict(sito=sito, lat=lat, lon=lon, anni_meteo=[int(anni[0]), int(anni[-1])], perdite=PERDITE_SISTEMA_PCT,
                   sezioni=righe[:-1], totale=righe[-1],
                   vita=[dict(anno=ANNO_INIZIO + i, resa=float(x), kwh=float(media[-1] * x)) for i, x in enumerate(resa)]),
              open(os.path.join(CARTELLA_LANCIO, "producibilita.json"), "w", encoding="utf-8"), ensure_ascii=False)
    figure = grafici_producibilita(righe, anni, annua, os.path.join(CARTELLA_LANCIO, "grafici_producibilita"))
    _excel_producibilita(os.path.join(CARTELLA_LANCIO, "producibilita_FV.xlsx"), righe, anni, annua, resa, sito)
    if GENERA_RELAZIONE:
        scrivi_relazione_producibilita(righe, anni, resa, sito, lat, lon, figure,
                                       os.path.join(CARTELLA_LANCIO, "relazione_producibilita_FV.docx"))
    print(f"\nSito: {sito}\nFatto in {time.time() - t0:.0f} s. Risultati in '{CARTELLA_LANCIO}'.")
    if MOSTRA_GRAFICI:
        import matplotlib.pyplot as plt
        plt.show()


def grafici_producibilita(righe, anni, annua, cartella):
    """P1: produzione media mensile, sezioni impilate. P2: produzione dell'impianto in ogni anno meteo."""
    import matplotlib
    if not MOSTRA_GRAFICI:
        matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    os.makedirs(cartella, exist_ok=True)
    colori = ["#133453", "#d9c400", "#4f86b8", "#1e7a3c", "#c8622d", "#7a5ea8", "#8fa3b5", "#2a9d9d"]
    sez, tot, out = righe[:-1], righe[-1], {}
    with plt.rc_context({"font.family": "serif", "font.serif": ["Times New Roman", "Liberation Serif", "DejaVu Serif"],
                         "font.size": 12}):
        fig, ax = plt.subplots(figsize=(7.6, 4.3))
        base = np.zeros(12)
        for i, s_ in enumerate(sez):
            v = np.array(s_["mensile"]) / 1000
            ax.bar(range(12), v, bottom=base, color=colori[i % len(colori)], width=.7, edgecolor="white", linewidth=.8,
                   label=f"{s_['nome']} ({_num(s_['kwp'], 0, 2)} kWp)")
            base += v
        for i, v in enumerate(base):
            ax.text(i, v + base.max() * .012, _it(v, 1), ha="center", va="bottom", fontsize=10.5)
        ax.set_xticks(range(12), [m[:3].capitalize() for m in MESI_IT])
        ax.set_ylabel("Produzione [MWh]")
        ax.set_ylim(0, base.max() * 1.1)
        ax.grid(axis="y", alpha=.25)
        ax.set_axisbelow(True)
        ax.spines[["top", "right"]].set_visible(False)
        if len(sez) > 1:
            ax.legend(loc="upper center", bbox_to_anchor=(.5, -.1), ncol=min(3, len(sez)), frameon=False, fontsize=11)
        fig.tight_layout()
        out["P1"] = os.path.join(cartella, "P1_produzione_mensile.png")
        fig.savefig(out["P1"], dpi=200, facecolor="white")
        plt.close(fig)

        fig, ax = plt.subplots(figsize=(7.6, 3.7))
        v = annua[-1] / 1000
        ax.bar(anni, v, color=colori[0], width=.7)
        ax.axhline(v.mean(), color="#c8622d", lw=1.8, ls="--", label=f"Media: {_it(v.mean(), 1)} MWh")
        ax.set_xticks(anni[::2])
        ax.set_ylabel("Produzione [MWh]")
        ax.set_xlabel("Anno meteorologico")
        ax.set_ylim(0, v.max() * 1.18)
        ax.grid(axis="y", alpha=.25)
        ax.set_axisbelow(True)
        ax.spines[["top", "right"]].set_visible(False)
        ax.legend(loc="upper right", frameon=False, fontsize=11)
        fig.tight_layout()
        out["P2"] = os.path.join(cartella, "P2_produzione_anni_meteo.png")
        fig.savefig(out["P2"], dpi=200, facecolor="white")
        plt.close(fig)
    return out


def _excel_producibilita(path, righe, anni, annua, resa, sito):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    wb.remove(wb.active)

    def foglio(nome, titolo, nota, intest, dati, formati, totale=True):
        ws = wb.create_sheet(nome)
        ws["A1"], ws["A1"].font = titolo, Font(name="Arial", size=12, bold=True)
        ws["A2"], ws["A2"].font = nota, Font(name="Arial", size=9, italic=True, color="555555")
        for j, x in enumerate(intest, 1):
            c = ws.cell(4, j, x)
            c.font, c.fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="133453")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = 26 if j == 1 else max(11, min(18, len(str(x)) + 2))
        ws.row_dimensions[4].height = 32
        for i, r in enumerate(dati, 5):
            for j, x in enumerate(r, 1):
                c = ws.cell(i, j, x)
                c.font = Font(name="Arial", size=10, bold=totale and i == 4 + len(dati))
                if j > 1:
                    c.number_format = formati[j - 2] if isinstance(formati, list) else formati
        ws.freeze_panes = "B5"

    sez = "Sezione"
    foglio("Riepilogo", f"Producibilità fotovoltaica - {sito}",
           f"PVGIS, media degli anni {anni[0]}-{anni[-1]}; perdite di sistema {_num(PERDITE_SISTEMA_PCT, 0, 1)}%; moduli nuovi. "
           "Azimut: 0 = sud, -90 = est, +90 = ovest.",
           [sez, "Potenza [kWp]", "Inclinazione [°]", "Azimut [°]", "Produzione [kWh/anno]", "Producibilità [kWh/kWp]",
            "Quota del totale", "Anno peggiore [kWh]", "Anno migliore [kWh]"],
           [[r["nome"], r["kwp"], r["inclinazione"], r["azimut"], r["kwh_anno"], r["kwh_kwp"], r["quota"], r["minimo"],
             r["massimo"]] for r in righe], ["#,##0.00", "0.0", "0.0", "#,##0", "#,##0", "0.0%", "#,##0", "#,##0"])
    mesi = [m.capitalize() for m in MESI_IT]
    foglio("Mensile_kWh", "Produzione media mese per mese [kWh]", "Media degli anni meteo.", [sez] + mesi + ["Anno"],
           [[r["nome"]] + r["mensile"] + [r["kwh_anno"]] for r in righe], "#,##0")
    foglio("Mensile_kWh_kWp", "Producibilità media mese per mese [kWh/kWp]", "Media degli anni meteo.", [sez] + mesi + ["Anno"],
           [[r["nome"]] + [x / r["kwp"] for x in r["mensile"]] + [r["kwh_kwp"]] for r in righe], "#,##0.0")
    foglio("Anni_meteo", "Produzione con il meteo di ogni anno [kWh]", "Moduli nuovi.", [sez] + [str(a) for a in anni],
           [[r["nome"]] + [float(x) for x in a] for r, a in zip(righe, annua)], "#,##0")
    foglio("Vita_utile", "Produzione anno per anno con il calo di resa dei moduli [kWh]",
           f"Meteo medio; resa -{_num(100 * DEGRADO_FV_PRIMO_ANNO, 0, 2)}% nel primo anno, poi -{_num(100 * DEGRADO_FV_ANNUO, 0, 2)} "
           "punti all'anno.", ["Anno", "Resa dei moduli"] + [r["nome"] for r in righe],
           [[ANNO_INIZIO + i, float(x)] + [r["kwh_anno"] * float(x) for r in righe] for i, x in enumerate(resa)],
           ["0.0%"] + ["#,##0"] * len(righe), totale=False)
    wb.save(path)


def scrivi_relazione_producibilita(righe, anni, resa, sito, lat, lon, figure, path):
    """Relazione breve: obiettivo, dati di ingresso, metodi, risultati, conclusioni."""
    sez, tot = righe[:-1], righe[-1]
    n, bl, nt, nf = len(sez), [], [0], [0]
    kw = lambda v: _num(v, 0, 2)
    par = lambda t, **o: bl.append(("p", t, dict(dict(j=True), **o)))
    tit = lambda t, l=1: bl.append(("h", t, l))

    def tab(t, intest, rr, larg):
        nt[0] += 1
        par(f"Tabella {nt[0]} - {t}", i=True, c=True, j=False, kn=True)
        bl.append(("tab", intest, rr, larg))

    def fig(f, t):
        nf[0] += 1
        bl.append(("img", f, 0.9))
        par(f"Figura {nf[0]} - {t}", i=True, c=True, j=False)

    if not (FILE_MASCHERINA and os.path.exists(FILE_MASCHERINA)):
        par("RELAZIONE SULLA PRODUCIBILITÀ DELL'IMPIANTO FOTOVOLTAICO", b=True, c=True, j=False)
        par(f"Sito: {sito}" + (f" - Committente: {COMMITTENTE}" if COMMITTENTE else ""), c=True, j=False)
        par(f"Data: {date.today():%d/%m/%Y}", c=True, j=False)
    uno = n == 1
    tit("1. Obiettivo")
    par(f"La relazione stima l'energia prodotta in un anno dall'impianto fotovoltaico da {kw(tot['kwp'])} kWp situato presso "
        f"{sito}" + ("." if uno else f", per ciascuna delle {_n_parola(n)} sezioni che lo compongono e per l'intero impianto."))
    tit("2. Dati di ingresso")
    par(f"Il sito si trova alle coordinate {_it(lat, 4)} N, {_it(lon, 4)} E. I moduli sono "
        + ("installati in aderenza alla copertura" if in_aderenza() else "montati su strutture ventilate, a terra o su pensilina")
        + f". La Tabella 1 riporta potenza ed esposizione " + ("dell'impianto." if uno else "di ogni sezione."))
    tab("Sezioni dell'impianto" if not uno else "Caratteristiche dell'impianto",
        ["Sezione", "Potenza [kWp]", "Inclinazione", "Orientamento"],
        [[r["nome"], kw(r["kwp"]), f"{_num(r['inclinazione'], 0, 1)}°", _esposizione(r["azimut"])] for r in sez]
        + ([] if uno else [["Totale impianto", kw(tot["kwp"]), "-", "-"]]), [5.5, 3.2, 3.0, 4.6])
    tit("3. Metodi")
    par(f"La produzione è calcolata con PVGIS, il servizio della Commissione europea che fornisce la produzione oraria degli anni "
        f"{anni[0]}-{anni[-1]} per le coordinate, l'inclinazione e l'orientamento indicati. Il calcolo tiene conto "
        f"dell'ombreggiamento dell'orizzonte e di perdite di sistema del {_num(PERDITE_SISTEMA_PCT, 0, 1)}%; non comprende le ombre di "
        "edifici, alberi e ostacoli vicini. I valori sono la media degli anni disponibili, con moduli nuovi e senza limitazioni "
        "di potenza dell'inverter.")
    par("Per \"producibilità\" si intende l'energia prodotta in un anno da ogni kWp installato: permette di confrontare "
        "esposizioni diverse a parità di potenza.")
    tit("4. Risultati")
    tit("4.1 Produzione annua", 2)
    ordin = sorted(sez, key=lambda r: -r["kwh_kwp"])
    par(f"In un anno medio l'impianto produce {_it(tot['kwh_anno'])} kWh, pari a {_it(tot['kwh_kwp'])} kWh per ogni kWp installato"
        f" (Tabella {nt[0] + 1})." + ("" if uno or round(ordin[0]["kwh_kwp"]) == round(ordin[-1]["kwh_kwp"]) else
        f" La sezione con la producibilità più alta è {ordin[0]['nome']} ({_it(ordin[0]['kwh_kwp'])} kWh/kWp), quella con la più "
        f"bassa è {ordin[-1]['nome']} ({_it(ordin[-1]['kwh_kwp'])} kWh/kWp)."))
    tab("Produzione annua media", ["Sezione", "Potenza [kWp]", "Produzione [kWh/anno]", "Producibilità [kWh/kWp]", "Quota"],
        [[r["nome"], kw(r["kwp"]), _it(r["kwh_anno"]), _it(r["kwh_kwp"]), _it(r["quota"], 1, pct=True)]
         for r in (sez if uno else righe)], [4.7, 2.7, 3.5, 3.5, 2.0])
    tit("4.2 Produzione mese per mese", 2)
    im, ix = int(np.argmin(tot["mensile"])), int(np.argmax(tot["mensile"]))
    par(f"La produzione va da {_it(tot['mensile'][im])} kWh in {MESI_IT[im]} a {_it(tot['mensile'][ix])} kWh in {MESI_IT[ix]} "
        f"(Figura {nf[0] + 1} e " + (f"Tabella {nt[0] + 1})." if n <= 4 else f"Tabelle successive)."))
    fig(figure["P1"], "Produzione media mese per mese" + ("" if uno else ", divisa per sezione"))
    colonne = sez if uno else righe
    for k in range(0, len(colonne), 5):                      # al massimo 5 colonne per tabella
        cc = colonne[k:k + 5]
        tab("Produzione media mensile [kWh]" + (" (continua)" if k else ""), ["Mese"] + [r["nome"] for r in cc],
            [[MESI_IT[m].capitalize()] + [_it(r["mensile"][m]) for r in cc] for m in range(12)]
            + [["Anno"] + [_it(r["kwh_anno"]) for r in cc]], [2.8] + [min(4.0, 13.6 / len(cc))] * len(cc))
    tit("4.3 Variabilità negli anni e calo di resa", 2)
    par(f"La produzione cambia con il meteo: con quello degli anni {anni[0]}-{anni[-1]} l'impianto avrebbe prodotto da "
        f"{_it(tot['minimo'])} kWh ({tot['anno_minimo']}) a {_it(tot['massimo'])} kWh ({tot['anno_massimo']}), come mostra la Figura "
        f"{nf[0] + 1}.")
    fig(figure["P2"], "Produzione dell'impianto con il meteo di ogni anno")
    par(f"La resa dei moduli diminuisce del {_num(100 * DEGRADO_FV_PRIMO_ANNO, 0, 2)}% nel primo anno e di "
        f"{_num(100 * DEGRADO_FV_ANNUO, 0, 2)} punti percentuali in ogni anno successivo. Con il meteo medio la produzione è quindi di "
        f"{_it(tot['kwh_anno'] * resa[0])} kWh nel primo anno e di {_it(tot['kwh_anno'] * resa[-1])} kWh dopo {len(resa)} anni; "
        f"in media, {_it(tot['kwh_anno'] * resa.mean())} kWh all'anno.")
    tit("5. Conclusioni")
    par(f"L'impianto da {kw(tot['kwp'])} kWp produce in un anno medio {_it(tot['kwh_anno'])} kWh ({_it(tot['kwh_kwp'])} kWh/kWp)"
        + ("." if uno else ": " + "; ".join(f"{r['nome']} {_it(r['kwh_anno'])} kWh" for r in sez) + "."))
    _scrivi_docx(bl, path)
    print(f"   Relazione: {path}")


def prepara_cartella_lancio():
    """Cartella dei risultati di questo lancio: CARTELLA_OUTPUT/AAAAMMGG_HHMMSS[_NOME_SIMULAZIONE] (mai una già esistente,
    così nessun risultato precedente viene sovrascritto); con SOTTOCARTELLA_PER_LANCIO = False è CARTELLA_OUTPUT."""
    global CARTELLA_LANCIO
    import re
    from datetime import datetime
    os.makedirs(CARTELLA_OUTPUT, exist_ok=True)
    if not SOTTOCARTELLA_PER_LANCIO:
        CARTELLA_LANCIO = CARTELLA_OUTPUT
        return CARTELLA_LANCIO
    etichetta = re.sub(r"[^\w\-]+", "_", str(NOME_SIMULAZIONE or "").strip()).strip("_")[:60]
    base = datetime.now().strftime("%Y%m%d_%H%M%S") + (f"_{etichetta}" if etichetta else "")
    nome, n = base, 1
    while True:
        try:
            os.makedirs(os.path.join(CARTELLA_OUTPUT, nome))   # fallisce se esiste già: nessuna sovrascrittura
            break
        except FileExistsError:
            n += 1
            nome = f"{base}_{n}"
    CARTELLA_LANCIO = os.path.join(CARTELLA_OUTPUT, nome)
    print(f"Risultati di questo lancio in: {os.path.abspath(CARTELLA_LANCIO)}")
    return CARTELLA_LANCIO


def main():
    global CON_BESS, ACCOPPIAMENTO_BESS
    if SOLO_PRODUCIBILITA:
        return calcola_producibilita()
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
    controlla_curva_capex_bess()                         # curva del costo dell'accumulo compilata (in DC va fatta dall'utente);
                                                         # serve anche senza accumulo, per la valutazione finale dell'accumulo
    controlla_voci_relazione()                           # voci di RELAZIONE_CONFRONTO / RELAZIONE_DETTAGLIO riconosciute
    prepara_cartella_lancio()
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
    # configurazioni singole: si simulano solo quelle, senza griglia
    voci = RELAZIONE_CONFRONTO if GENERA_RELAZIONE and relazione_per_configurazioni() else CONFIGURAZIONI_SINGOLE
    voci = [v for v in map(_voce_relazione, voci or []) if isinstance(v, tuple)]
    coppie = list(dict.fromkeys((p, e if CON_BESS else 0.0) for p, e in voci)) or None
    A20 = analizza(sc20, fv_list, bess_list, f"Simulazione {VITA_UTILE} anni (bootstrap)",
                   os.path.join(CARTELLA_LANCIO, "grafici_20anni"), coppie)
    ACL = analizza(sccl, fv_list, bess_list,
                   f"Anno cliente {storico.index[0]:%d/%m/%Y}-{storico.index[-1]:%d/%m/%Y} (dati diretti)",
                   os.path.join(CARTELLA_LANCIO, "grafici_anno_cliente"), coppie)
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
    if GENERA_RELAZIONE:                                 # configurazioni A, B, C, D della relazione e loro dettaglio
        A20["relazione"] = prepara_relazione(A20)
    xls = os.path.join(CARTELLA_LANCIO, "risultati_fv_bess.xlsx")
    esporta_excel(xls, A20, ACL, marg_fv, marg_bess, confronti, A20["fl"], A20["kpi"], ACL["dim_bess"], bil,
                  A20.get("relazione"))
    salva_serie(sc20, A20["r"], os.path.join(CARTELLA_LANCIO, "serie_quartoraria_anno1_bootstrap.csv"))
    salva_serie(sccl, ACL["r"], os.path.join(CARTELLA_LANCIO, "serie_quartoraria_anno_cliente.csv"))
    if not CON_BESS:
        valuta_accumulo(A20, ACL, xls)
    if GENERA_RELAZIONE:
        if GENERA_RELAZIONE_ANNO_CLIENTE:
            scrivi_relazione_anno_cliente(ACL, os.path.join(CARTELLA_LANCIO, "relazione_anno_cliente_FV_BESS.docx"))
        if relazione_per_configurazioni():
            scrivi_relazione_configurazioni(A20, os.path.join(CARTELLA_LANCIO, "relazione_configurazioni_FV_BESS.docx"))
        else:
            scrivi_relazione(A20, os.path.join(CARTELLA_LANCIO, "relazione_20anni_FV_BESS.docx"))
    if GENERA_BUSINESS_PLAN:
        scrivi_business_plan(A20, os.path.join(CARTELLA_LANCIO, "business_plan_FV_BESS.docx"))
    print(f"\nSito: {sito}\nFatto in {time.time() - t0:.0f} s. Risultati in '{CARTELLA_LANCIO}'.")
    if MOSTRA_GRAFICI:
        import matplotlib.pyplot as plt
        plt.show()


if __name__ == "__main__":
    main()
