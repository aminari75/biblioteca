# La mia biblioteca: installazione

## 1. Script nel foglio (una volta sola, 3 minuti)
1. Apri il Google Sheet "Libri" > menu **Estensioni > Apps Script**.
2. Cancella il contenuto di `Codice.gs` e incolla tutto il file `Code.gs`.
3. Alla riga `const PIN = 'CAMBIAMI';` metti un PIN tuo (es. `const PIN = 'Libri2026x';`). Salva.
4. **Esegui il deployment > Nuovo deployment** > tipo **App web**.
   - Esegui come: **Me**
   - Chi ha accesso: **Chiunque** (serve perché l'app possa chiamarlo; senza PIN non risponde con i dati)
5. Autorizza l'accesso al tuo account quando richiesto (avviso "app non verificata": Avanzate > Vai al progetto).
6. Copia l'**URL dell'app web** (finisce con `/exec`).

## 2. App
1. Apri il link dell'app, tocca **Impostazioni**, incolla URL e PIN, salva.
2. Installa:
   - **Windows (Chrome/Edge)**: icona "Installa" nella barra indirizzi.
   - **Android (Chrome)**: menu ⋮ > **Aggiungi a schermata Home / Installa app**.
3. Ripeti il punto 1 su ogni dispositivo (URL e PIN restano salvati lì).

## Come funziona
- A ogni apertura (e quando torni sull'app dopo 10 minuti) legge il foglio: i libri nuovi compaiono con l'etichetta "nuovo" e la trama viene cercata subito.
- **Biografia autore**: Wikipedia IT (poi EN), verificata con gli anni di nascita/morte del foglio. Se non trova la persona giusta lo dice.
- **Trama**: Google Books (italiano), poi Wikipedia IT, poi Open Library, poi Google Books in altre lingue. Nella scheda ci sono anche i link di ricerca su Amazon, Feltrinelli, IBS, Mondadori Store, Goodreads, Anobii. Fonte sempre indicata. Se non trova nulla lo dice: nessun testo inventato.
- **Aggiungi libro**: scrive solo in GLOBALE, nella riga giusta in ordine alfabetico (autore, poi titolo). Avvisa se il libro c'è già.
- **Trama scritta a mano**: se non viene trovata (o è sbagliata) puoi incollarla tu dal pulsante nella finestra Trama. Viene salvata nel foglio **TRAME** (creato in automatico, GLOBALE non viene toccato) e arriva su tutti i dispositivi.
- **Biografia scritta a mano**: stessa cosa per gli autori, salvata nel foglio **BIO_AUTORI**. Vale per tutti i libri di quell'autore.
- **Condivisione tra dispositivi**: ogni trama o biografia trovata (e ogni "non trovata") viene scritta nei fogli TRAME e BIO_AUTORI. Gli altri dispositivi la ricevono alla sincronizzazione, senza riscaricarla. Le versioni scritte a mano hanno sempre la precedenza.
- **Modifica dati**: nella scheda del libro. Salva in GLOBALE (trova la riga per autore+titolo, la risposta in ordine alfabetico se cambiano). Il macrogenere non si modifica: lo calcolano le formule dal genere.
- **Letti / da leggere**: pulsante su ogni libro e nella scheda; "Segna tutti" sull'elenco filtrato (es. un macrogenere), con conferma. Filtri Letti/Da leggere in home e in ISPIRAMI. Salvato nel foglio **APP_LETTI** (per opera: tutte le edizioni insieme).
- **Trame da Calibre**: in Calibre seleziona tutti i libri (Ctrl+A), freccina accanto a **Converti libri > Crea un catalogo dei libri**, formato **CSV**, OK. Calibre aggiunge un libro "Catalog": tasto destro > **Salva su disco** (o Apri cartella contenente) e prendi il file .csv. Nell'app: Impostazioni > **Scegli il file CSV di Calibre**. Riempie solo le trame mancanti o non trovate, mai quelle scritte a mano, e le condivide tramite il foglio TRAME.
- Privacy: il codice dell'app è pubblico, i dati no. I libri passano solo dal tuo script protetto da PIN e restano in cache sul dispositivo.
- Se modifichi lo script: Esegui il deployment > Gestisci deployment > modifica > Nuova versione (l'URL resta uguale).
