# Simulatore FV + BESS - applicazione web

Interfaccia a schede (menu a tendina, interruttori, campi numerici) per il simulatore `simulatore_fv_bess.py` (rev11). Funziona dal browser, quindi anche da telefono: il calcolo gira su un server, sul telefono non serve codice.
Alla fine scarichi la relazione in PDF e Word, l'Excel dei risultati e il registro del calcolo.

## File
- `app.py` interfaccia (Streamlit)        - `runner.py` esegue il simulatore in un processo separato
- `simulatore_fv_bess.py` il simulatore   - `dati/` prezzi GME 2025 e consumi di esempio
- `requirements.txt`, `packages.txt` (LibreOffice per i PDF), `.streamlit/config.toml`

Per aggiornare il simulatore basta sostituire `simulatore_fv_bess.py` con la nuova revisione: i valori predefiniti
del modulo vengono letti dal file stesso.

## Opzione A - su Internet, apribile dal telefono (Streamlit Community Cloud, gratuito)
1. Crea un repository GitHub **privato** e carica tutti i file di questa cartella.
2. Vai su https://share.streamlit.io, accedi con GitHub, "Create app", scegli il repository e `app.py`.
3. In "Advanced settings > Secrets" scrivi:  `password = "scegli-una-password"`  (senza password chiunque abbia il link
   potrebbe usare l'app e vedere i file caricati).
4. Apri il link dal telefono; "Aggiungi a schermata Home" lo trasforma in un'icona.
Nota: i file dei consumi e il codice stanno sui server del servizio scelto. Per dati sensibili usa l'opzione B.

## Opzione B - su un PC o server dell'ufficio (dati in azienda)
Serve Python 3.10+ (consigliato un ambiente conda/venv dove si può usare pip) e LibreOffice per i PDF.
    pip install -r requirements.txt
    streamlit run app.py --server.address 0.0.0.0 --server.port 8501
Dal telefono, collegato alla stessa rete Wi-Fi, apri `http://IP-DEL-PC:8501`. Per usarla anche fuori sede serve una VPN
(o un servizio come Tailscale): non esporre la porta direttamente su Internet. Password: variabile d'ambiente `SIM_PASSWORD`.

## Novità rev11
- Tre tipi di calcolo in cima alla pagina: **Cerca la taglia migliore** (griglia), **Configurazioni scelte da me** (una o più
  taglie precise, senza griglia né matrici: fino a 8 a distanza, fino a 4 in sito) e **Solo producibilità** (ogni sezione con la
  sua potenza e il totale; niente consumi, prezzi e batteria).
- **Moduli in aderenza**: niente disegno del campo a terra, solo l'ingombro dei moduli con 2,5 cm tra l'uno e l'altro (modificabile).
- Business plan tolto. Autoconsumo in sito: l'incentivo sull'energia autoconsumata parte da 0.
- Grafica nuova con i colori di WattLas; bozze e archivio in alto a destra.

## Novità rev10
- **Che relazione ti serve?** (sezione 6): «Configurazioni già scelte» scrive la relazione per configurazioni decise
  con il cliente (es. `500+800; 350+800; 500+450`): un capitolo per configurazione con energia, giornata media e tipica,
  flussi di cassa del primo anno mese per mese e di tutti gli anni con la media, bolletta e differenza, superficie e
  piante del campo, poi confronto e conclusioni. La griglia FV x BESS viene ridotta da sola a quelle taglie (pochi
  secondi). Solo autoconsumo a distanza.
- Capitolo facoltativo sull'**iperammortamento** (L. 199/2025, DI 7/5/2026 art. 8): moduli di lettera b) o c), sezione
  agevolata automatica o in kWp, aliquota IRES.
- **Crescita dei consumi**: nuova scelta «Nessuna crescita» (predefinita); si mostra solo il valore della modalità scelta.
- Componenti del prezzo di acquisto aggiornate dalle bollette Axpo; inflazione predefinita 1,8% su vendita, bolletta e
  costi di esercizio.
- **Costi di esercizio fissi** (es. 5.000 €/anno, come Falconiere) in alternativa a €/kWp + % accumulo.
- Relazione per configurazioni impaginata come quella inviata al Falconiere (rev1 del 15/12).
- Pulsante per scaricare i dati PVGIS (`pvgis_cache.json`) a fine simulazione.
- Excel: fogli `Flussi_mese_<n>` e `Flussi_anno_<n>` con bolletta, differenza e colonna vuota per la rata del mutuo.

## Uso
- **Salva per ora**: salva i dati inseriti, anche se incompleti, compresi i file caricati. La bozza si riprende da
  "Bozze", in alto a destra; da lì si può anche scaricare come zip e ricaricarla in seguito.
- **Svuota campi**: riporta tutti i campi ai valori predefiniti (chiede conferma). Dopo una simulazione riuscita i campi
  si svuotano da soli; i dati usati restano nella cartella della simulazione, in archivio.
- La simulazione gira sul server in un processo separato: si può chiudere la pagina o bloccare il telefono. Riaprendo
  l'app compare il riquadro "Simulazione in corso" (pulsante "Segui") e, a calcolo finito, la si apre dall'archivio.

## Limiti
- Massimo 3.000 configurazioni per simulazione (circa 0,5 s ciascuna con numba, molto di più senza).
- Il primo calcolo per un sito scarica 19 anni di dati PVGIS (1-2 minuti); poi restano in cache sul server.
- Il tempo massimo di una simulazione è 12 ore (`TIMEOUT_S` in `app.py`).
- Archivio: ogni simulazione resta in una cartella `AAAAMMGG_HHMMSS_nome` (cartella `archivio_simulazioni` accanto ad
  `app.py`, oppure quella indicata dalla variabile d'ambiente `SIM_JOBS_DIR`) e si riapre da "Archivio", in
  alto a destra. L'app non cancella né sovrascrive nulla. Su Streamlit Community Cloud il disco si azzera quando
  l'app si riavvia o viene aggiornata (e un riavvio interrompe le simulazioni in corso): scarica sempre lo zip di
  simulazioni e bozze che ti servono. Su un PC dell'ufficio (opzione B) imposta `SIM_JOBS_DIR` su una cartella di rete
  con backup.
