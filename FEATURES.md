# Funzionalità

Inventario ricavato dal vero Word con UI Automation (`tools/inventory-ribbon.ps1` → `docs/word-ribbon-inventory.json`): Word viene avviato con finestra visibile su un documento vuoto creato dallo script, si seleziona ogni scheda del ribbon e si leggono gruppi e comandi. Nessun documento dell'utente viene aperto. Priorità: **P0** richiesto dal brief, **P1** utile, **P2** avanzato. Si spunta `[x]` solo ciò che è implementato **e** coperto da test automatici (xunit, corpus Word via COM, autotest dell'interfaccia reale).

## File (fuori dal ribbon)
- [x] **P0** Nuovo / Apri / Salva / Salva con nome (.docx nativo, salvataggio atomico) — test round-trip e autotest UI
- [x] **P0** Esporta in PDF (stessa pipeline di layout) — test PDF su tutto il corpus + autotest UI
- [x] **P0** Stampa (paginatore sul layout, finestra di stampa di sistema) — verificato con scrittura XPS dal paginatore nell'autotest UI; la stampa su carta reale non è stata provata
- [x] **P0** Annulla / Ripeti (istantanee XML, digitazione raggruppata)
- [x] **P0** Stampa: intervallo di pagine e copie (fascicolate o no) scelti nella finestra di stampa sono applicati alle pagine stampate — test Core (PrintPlan); la stampa su carta reale non è stata provata
- [x] **P1** Intestazione / piè di pagina: la finestra conserva i campi PAGE/NUMPAGES (testo, allineamento e tipo di numero riletti dal file); contenuti complessi (più righe, tabulazioni, altri campi, testo dopo il numero) si modificano sul foglio invece di essere riscritti; «Numero di pagina» non duplica più «Pagina X di Y» a clic ripetuti — test Core
- [x] **P1** Imposta pagina: Legal e Letter distinti (si confrontano entrambe le dimensioni) — test Core
- [x] **P1** Menu contestuale del documento (tasto destro): Taglia, Copia, Incolla, Collegamento, Segnalibro, Carattere, Paragrafo; in sola lettura solo Copia
- [x] **P1** Scorciatoie Ctrl+> / Ctrl+< (ingrandisci/riduci carattere, anche con tastiera italiana) e launcher del gruppo Stili (scelta dello stile); tolto il launcher vuoto di Appunti; la casella Cerca apre i menu di Colonne, Interruzioni, Elimina
- [x] **P0** Selezione, caret, frecce, Home/End, PagSu/PagGiù, Ctrl+frecce, doppio/triplo click — test sessione + autotest UI
- [x] **P0** Scheda Powers: interruttore Modalità scura, impostazioni in %APPDATA%\PowerNotes\settings.json (predefinito scuro, file corrotto gestito) — test con mouse reale, screenshot dei due temi, riavvio, file corrotto
- [x] **P1** Richiesta di salvataggio moderna (nome, percorso, Sfoglia, conferma sovrascrittura) e finestre tematiche al posto delle finestre di sistema — test sessione; tra documenti le immagini sono omesse
- [x] **P1** Casella Cerca del titolo: esegue comandi o cerca nel testo — autotest UI
- [x] **P1** Powers · Uniforma: toglie font, dimensione, colore, evidenziazione e sfondo diretti (selezione o corpo), anteprima con conteggio, un solo annulla — test Core su 5 file del corpus + riapertura in Word
- [x] **P1** Powers · Scudo privacy: analizza autori, società, proprietà, commenti/revisioni, persone, percorsi, miniatura; crea una copia ripulita e la ricontrolla; elenca gli avvisi — test: dati noti assenti in ogni parte, originale identico byte per byte, copia valida e aperta da Word
- [x] **P0** Pulsante ingrandisci/ripristina con icona e tooltip a seconda dello stato; ribbon adattivo (gruppi compatti, poi menu «⋯») — autotest UI + screenshot a 1500/1100/800/700 px
- [x] **P0** Intestazione/piè di pagina modificabili sul foglio (doppio clic, Esc) — test sessione + autotest UI
- [ ] **P2** Salvataggio con password, firma, versioni

## Scheda Home

### Appunti
- [x] **P0** Incolla — testo e formattazione (tra documenti di PowerNotes)
- [x] **P0** Taglia — idem
- [x] **P0** Copia — idem
- [x] **P1** Copia formato — clic col cursore sul testo di origine, poi la selezione col mouse riceve il formato diretto del carattere (non quello di paragrafo); secondo clic annulla; un solo annulla — test Core
- [ ] **P2** Appunti di Office...

### Carattere
- [x] **P0** Ingrandisci carattere — passi 8-72
- [x] **P0** Riduci carattere — passi 8-72
- [x] **P1** Cancella formattazione — toglie la formattazione diretta dei caratteri (selezione), annullabile — test sessione
- [x] **P0** Grassetto
- [x] **P0** Corsivo
- [x] **P0** Sottolineato
- [x] **P0** Barrato
- [x] **P0** Pedice
- [x] **P0** Apice
- [x] **P0** Carattere... — finestra Carattere completa (launcher del gruppo)
- [x] **P0** Colore evidenziatore testo
- [x] **P0** Colore carattere
- [x] **P0** Tipo di carattere
- [x] **P0** Dimensione carattere
- [x] **P1** Maiuscole/minuscole — inizio frase, minuscole, MAIUSCOLE, Iniziali Maiuscole, inverti; sulla selezione o sulla parola al cursore, formattazione e lunghezza intatte, un solo annulla — test Core
- [ ] **P2** Effetti testo e tipografia

### Paragrafo
- [x] **P0** Elenchi puntati
- [x] **P0** Elenchi numerati
- [x] **P0** Riduci rientro
- [x] **P0** Aumenta rientro
- [x] **P1** Ordina... — paragrafi selezionati A-Z / Z-A (consecutivi, stesso blocco; rifiutato attraverso tabelle e interruzioni di sezione), un solo annulla — test Core
- [x] **P1** Mostra tutto — ¶, punti sugli spazi, frecce sulle tabulazioni e ↵ sugli a capo, solo a schermo
- [x] **P0** Allinea a sinistra
- [x] **P0** Allinea al centro
- [x] **P0** Allinea a destra
- [x] **P0** Giustifica
- [x] **P1** Bordi — paragrafo: nessuno, contorno o singolo lato (attiva/disattiva), linea singola 0,5 pt; il layout li disegna (schermo, PDF, stampa) — test Core + validatore
- [x] **P0** Paragrafo...
- [x] **P1** Sfondo — paragrafo, palette di 12 colori o nessuno; disegnato dal layout — test Core + validatore
- [x] **P0** Elenco a più livelli — pulsante dedicato (1. 1.1. 1.1.1.); livelli con Aumenta/Riduci rientro o Tab
- [x] **P0** Interlinea e spaziatura paragrafo — finestra Paragrafo e menu interlinea

### Stili
- [x] **P0** Stili — galleria: Normale, Titolo, Sottotitolo, Titolo 1-3, Citazione, Paragrafo elenco

### Modifica
- [x] **P0** Trova
- [x] **P0** Sostituisci...
- [x] **P0** Seleziona — Seleziona tutto

### Voce
- [ ] **P2** Dettatura

### Riservatezza
- [ ] **P2** Riservatezza

### Editor
- [ ] **P2** Editor

### Componenti aggiuntivi
- [ ] **P2** Add‑ins

## Scheda Inserisci

### Pagine
- [x] **P1** Pagina vuota — due interruzioni di pagina al cursore, un solo annulla — test sessione
- [x] **P0** Interruzione di pagina

### Tabelle
- [x] **P0** Tabella — inserimento, celle unite, righe/colonne
- [x] **P1** Layout di tabella · Dividi celle (in 2-12 colonne, anche celle unite) e Dividi tabella (paragrafo vuoto fra le due) — test Core, un solo annulla, validatore Open XML
- [x] **P1** Layout di tabella · Adatta (contenuto / finestra / larghezza fissa), Distribuisci righe e colonne — test Core
- [x] **P1** Layout di tabella · Ordina (crescente/decrescente, numerico o testo, intestazione ripetuta ferma; rifiutato con celle unite), Ripeti righe di intestazione, Converti in testo (celle separate da tabulazione)
- [x] **P1** Layout di tabella · Seleziona (cella, riga, colonna, tabella), Visualizza griglia (contorni tratteggiati a schermo), Proprietà (allineamento, larghezza %, altezza minima righe; il layout rispetta l'allineamento)

### Illustrazioni
- [x] **P2** Icone — galleria minima (22 icone del set proprio dell'app) inserita come immagine PNG trasparente, colore e dimensione a scelta, annullabile — test Core (InsertImageData); non sono SVG
- [x] **P0** Immagini — inline PNG/JPEG/GIF/BMP
- [x] **P1** Forme — versione minima: 9 forme di base (rettangolo, rettangolo arrotondato, ellisse, triangolo, triangolo rettangolo, rombo, esagono, freccia, stella a 5 punte) con riempimento/contorno, ancorate al paragrafo (testo sopra e sotto), disegnate a schermo, in PDF e in stampa, annullabili — test Core + validatore; senza testo interno, rotazione, linee e connettori

### Elementi multimediali
- [ ] **P2** Video online...

### Collegamenti
- [x] **P1** Collegamento — su selezione (o testo nuovo) a indirizzo http/https/mailto/ftp o a un segnalibro («#nome»); cambio e rimozione; Ctrl+clic apre. Indirizzi con altri schemi (javascript:, file:, data:) rifiutati — test Core + riapertura + validatore
- [x] **P1** Segnalibro... — aggiungi (nome valido, stesso nome = sposta), vai a, elimina; sopravvive al salvataggio — test Core

### Commenti
- [x] **P1** Commento — sulla selezione (comments.xml, intervallo e richiamo come Word), autore dalle impostazioni; solo testo, sfondo sul testo commentato, modifica del testo e risposte (commentsExtended, piatte sotto il commento radice), senza palloncini — test Core + validatore

### Intestazione e piè di pagina
- [x] **P0** Intestazione — finestra dedicata
- [x] **P0** Piè di pagina — finestra dedicata
- [x] **P0** Numero di pagina — Pagina X di Y nel piè di pagina

### Testo
- [ ] **P2** Riga della firma
- [x] **P2** Data e ora... — formati breve/esteso/ora/completo come testo fisso (non campo DATE)
- [ ] **P2** Oggetto...
- [ ] **P2** Parti rapide
- [ ] **P2** WordArt
- [ ] **P2** Capolettera

### Simboli
- [ ] **P1** Equazione
- [x] **P1** Simbolo — 32 simboli frequenti scelti da elenco, inseriti come testo

### eSignature
- [ ] **P2** Campi eSignature edizione Standard

## Scheda Progettazione

### Formattazione documento
- [ ] **P2** Set di stili
- [ ] **P2** Imposta come predefinito
- [ ] **P2** Temi
- [ ] **P2** Colori
- [ ] **P2** Tipi di carattere
- [ ] **P2** Spaziatura paragrafo
- [ ] **P2** Effetti

### Set di stili
- [ ] **P2** Set di stili

### Sfondo pagina
- [x] **P2** Bordi pagina... — riquadro singolo o doppio (colore, spessore, distanza, da pagina o da testo) su tutte le sezioni, disegnato a schermo e in PDF — test Core + validatore
- [x] **P2** Filigrana — testo grigio chiaro diagonale o orizzontale (forma VML textpath come Word) in tutte le intestazioni, dietro il testo, a schermo, in PDF e in stampa; lettura delle filigrane di Word — test Core + validatore
- [x] **P2** Colore pagina — w:background + displayBackgroundShape, disegnato a schermo e in PDF — test Core + validatore

## Scheda Layout

### Imposta pagina
- [x] **P0** Imposta pagina... — formato, orientamento, margini
- [x] **P0** Margini — in Imposta pagina
- [x] **P0** Orientamento
- [x] **P0** Dimensioni — A4, A5, Letter, Legal
- [x] **P0** Colonne — menu 1/2/3 colonne uguali
- [x] **P0** Interruzioni — pagina, sezione pagina successiva, sezione continua
- [x] **P1** Numeri di riga — nessuno / continui / riavvia a ogni pagina / a ogni sezione (lnNumType su tutte le sezioni), disegnati nel margine su schermo, PDF e stampa; esclusi tabelle, note, intestazioni e paragrafi con «sopprimi numeri di riga» — test Core e layout; un numero per pagina anche con più colonne

### Paragrafo
- [ ] **P2** Aumenta
- [ ] **P2** Diminuisci
- [x] **P0** Paragrafo...

### Disponi
- [ ] **P2** Porta avanti
- [ ] **P2** Porta indietro
- [ ] **P2** Riquadro di selezione...
- [ ] **P2** Posizione
- [ ] **P2** Testo a capo
- [ ] **P2** Allinea
- [ ] **P2** Raggruppa
- [ ] **P2** Ruota

## Scheda Riferimenti

### Sommario
- [ ] **P2** Aggiorna sommario...
- [ ] **P1** Sommario
- [ ] **P2** Aggiungi testo

### Note a piè di pagina
- [x] **P1** Inserisci nota a piè di pagina — scheda Riferimenti: richiamo al cursore + testo nota (crea la parte note se manca), impaginata a fondo pagina (schermo, PDF, stampa), annullabile, salvataggio valido per il validatore Open XML — test sessione e layout; la nota non è modificabile sul foglio dopo l'inserimento
- [x] **P2** Inserisci nota di chiusura — richiamo + testo, elencate in fondo al documento con numeri romani minuscoli (schermo, PDF, stampa), annullabile — test Core e layout; non modificabile sul foglio dopo l'inserimento
- [x] **P2** Nota successiva — porta il cursore sul richiamo di nota (a piè di pagina o di chiusura) seguente, poi ricomincia — test Core
- [ ] **P2** Mostra note
- [ ] **P2** Finestra di dialogo Note a piè di pagina e di chiusura...

### Citazioni e bibliografia
- [ ] **P2** Gestisci fonti...
- [ ] **P2** Stile
- [ ] **P2** Inserisci citazione
- [ ] **P2** Bibliografia
- [ ] **P2** Cambia provider

### Didascalie
- [ ] **P2** Inserisci didascalia...
- [ ] **P2** Inserisci indice delle figure...
- [ ] **P2** Aggiorna tabella

### Indice
- [ ] **P2** Segna voce...
- [ ] **P2** Inserisci indice...
- [ ] **P2** Aggiorna indice

### Indice delle fonti
- [ ] **P2** Segna citazione...
- [ ] **P2** Inserisci indice delle fonti...
- [ ] **P2** Aggiorna tabella

## Scheda Lettere

### Crea
- [ ] **P2** Buste...
- [ ] **P2** Etichette...

### Inizia stampa unione
- [ ] **P2** Modifica elenco destinatari...
- [ ] **P2** Inizia stampa unione
- [ ] **P2** Seleziona destinatari

### Inserisci campi
- [ ] **P2** Evidenzia campi unione
- [ ] **P2** Blocco di indirizzi...
- [ ] **P2** Formula di apertura...
- [ ] **P2** Inserisci campo unione
- [ ] **P2** Corrispondenza campi...
- [ ] **P2** Aggiorna etichette
- [ ] **P2** Regole

### Anteprima risultati
- [ ] **P2** Anteprima risultati
- [ ] **P2** Primo
- [ ] **P2** Precedente
- [ ] **P2** Successivo
- [ ] **P2** Ultimo
- [ ] **P2** Trova destinatario...
- [ ] **P2** Controllo errori...
- [ ] **P2** Record

### Fine
- [ ] **P2** Finalizza e unisci

## Scheda Revisione

### Strumenti di correzione
- [ ] **P2** Editor
- [ ] **P1** Ortografia e Grammatica
- [ ] **P2** Thesaurus...
- [x] **P1** Conteggio parole — finestra (pagine, parole, caratteri con/senza spazi, paragrafi; selezione e documento) e barra di stato «X di Y parole» con selezione; la finestra mostra anche il totale con note e caselle di testo; intestazioni escluse — test Core

### Comandi vocali
- [ ] **P2** Leggi ad alta voce

### Accessibilità
- [ ] **P2** Verifica accessibilità

### Lingua
- [ ] **P2** Lingua

### Commenti
- [x] **P1** Nuovo commento — scheda Revisione e Inserisci (finestra con testo e autore)
- [x] **P2** Elimina — commento sul cursore
- [ ] **P2** Precedente
- [ ] **P2** Successivo
- [x] **P2** Mostra commenti — elenco in una finestra (autore, testo ancorato)

### Rilevamento modifiche
- [ ] **P1** Rilevamento modifiche (registrazione delle proprie modifiche non implementata)
- [x] **P1** Accetta/Rifiuta (cursore, selezione, tutte) e Precedente/Successiva — scheda Revisione: testo inserito/cancellato, spostamenti, segni di paragrafo (fusione), righe di tabella, cambi di formato carattere/paragrafo; solo corpo, tutte insieme; annullabile — test Core + validatore

### Confronta
- [ ] **P2** Confronta

### Proteggi
- [ ] **P2** Proteggi

### Input penna
- [ ] **P2** Nascondi input penna

## Scheda Visualizza

### Visualizzazioni
- [x] **P2** Modalità di lettura — solo lettura senza ribbon né righelli, adatta alla larghezza, Esc o Layout di stampa per uscire (anche dalla barra di stato); modifiche da tastiera/ricerca comandi bloccate — verificato nell'interfaccia
- [x] **P0** Layout di stampa — unica vista

### Immersiva
- [ ] **P2** Focus
- [ ] **P2** Strumento di lettura immersiva

### Spostamento tra pagine
- [ ] **P2** Verticale
- [ ] **P2** Orizzontale

### Mostra
- [ ] **P1** Righello
- [x] **P2** Griglia — linee ogni 0,5 cm sulla pagina, solo a schermo
- [x] **P2** Riquadro di spostamento — elenco dei titoli (livello struttura) con rientro per livello, un clic porta il cursore; si aggiorna con le modifiche — test Core (Headings)

### Zoom
- [x] **P0** Zoom... — pulsanti −/+/100% e Ctrl+rotella
- [x] **P0** 100%
- [ ] **P1** Una pagina
- [x] **P2** Più pagine — due pagine affiancate con zoom adattato; Una pagina / 100% / Larghezza pagina tornano a una colonna
- [ ] **P1** Larghezza pagina

### Finestra
- [ ] **P2** Nuova finestra
- [ ] **P2** Disponi tutto
- [ ] **P2** Dividi
- [ ] **P2** Affianca
- [ ] **P2** Scorrimento sincrono
- [ ] **P2** Reimposta posizione finestra
- [ ] **P2** Cambia finestra

### Macro
- [ ] **P2** Visualizza macro
- [ ] **P2** Macro

### SharePoint
- [ ] **P2** Proprietà

## Scheda Sviluppo

### Codice
- [ ] **P2** Visual Basic
- [ ] **P2** Macro
- [ ] **P2** Registra macro...
- [ ] **P2** Sospendi registrazione
- [ ] **P2** Sicurezza macro

### Componenti aggiuntivi
- [ ] **P2** Componenti aggiuntivi
- [ ] **P2** Componenti aggiuntivi di Word...
- [ ] **P2** Componenti aggiuntivi COM...

### Controlli
- [ ] **P2** Controllo contenuto RTF
- [ ] **P2** Controllo contenuto testo normale
- [ ] **P2** Controllo contenuto immagine
- [ ] **P2** Controllo contenuto raccolta blocchi predefiniti
- [ ] **P2** Controllo contenuto di tipo casella di controllo
- [ ] **P2** Controllo contenuto casella combinata
- [ ] **P2** Controllo contenuto casella di riepilogo a discesa
- [ ] **P2** Controllo contenuto Selezione data
- [ ] **P2** Controllo contenuto sezione ripetuta
- [ ] **P2** Modalità progettazione
- [ ] **P2** Proprietà
- [ ] **P2** Strumenti legacy
- [ ] **P2** Raggruppa

### Mapping
- [ ] **P2** Riquadro mapping XML

### Proteggi
- [ ] **P2** Blocca autori
- [ ] **P2** Limita modifica

### Modelli
- [ ] **P2** Modello di documento

## Scheda Guida
