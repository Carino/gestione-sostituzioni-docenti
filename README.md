# 🏫 Gestione Sostituzioni Docenti (v4.6)

> **Applicazione desktop professionale in PySide6 (Qt 6) per l'automazione, l'ottimizzazione e l'assegnazione trasparente ed equa delle supplenze scolastiche giornaliere.**  
> *Sviluppata specificamente per Istituti Scolastici Superiori, Istituti Alberghieri (IPSEOA) e Secondari di Secondo Grado.*

[![Python](https://img.shields.io/badge/Python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue.svg)](https://www.python.org/)
[![GUI](https://img.shields.io/badge/GUI-PySide6%20(Qt%206)-brightgreen.svg)]()
[![Database](https://img.shields.io/badge/Database-SQLite3-lightgrey.svg)]()
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows-success.svg)]()

---

## 📖 Indice dei Contenuti
1. [Panoramica e Obiettivi](#-panoramica-e-obiettivi)
2. [Algoritmo di Assegnazione e Priorità (v4.0)](#-algoritmo-di-assegnazione-e-priorità-v40)
3. [I 6 Riquadri Dati e Modelli Excel Ufficiali](#-i-6-riquadri-dati-e-modelli-excel-ufficiali)
4. [Materia Alternativa e Religione Cattolica](#-materia-alternativa-e-religione-cattolica)
5. [Nuova Interfaccia Grafica PySide6](#-nuova-interfaccia-grafica-pyside6)
6. [Procedura Operativa Giornaliera](#-procedura-operativa-giornaliera)
7. [Archivio Storico e Backup Automatici](#-archivio-storico-e-backup-automatici)
8. [Esportazione e Stampe Ufficiali](#-esportazione-e-stampe-ufficiali)
9. [Architettura del Progetto](#-architettura-del-progetto)
10. [Installazione e Avvio](#-installazione-e-avvio)

---

## 🏢 Panoramica e Obiettivi

Il software **Gestione Sostituzioni Docenti v4.6** automatizza il processo quotidiano di copertura delle classi scoperte a causa di assenze (anche plurigiornaliere con gestione dei supplenti nominati), missioni/incarichi fuori sede, permessi brevi (con registro recuperi ex Art. 16 CCNL Scuola) e uscite didattiche, segnalando anche eventuali **proposte di anticipo ora** dei docenti della stessa classe.

L'applicazione incrocia istantaneamente gli orari curricolari, gli orari personali dei docenti, le ore a disposizione (`D / DISP`), le attività di potenziamento, i docenti di sostegno e le disponibilità a pagamento per proporre la soluzione ottimale ed economica:

* ⏱️ **Risparmio dell'80% del tempo** nell'elaborazione quotidiana del prospetto supplenze.
* ⚖️ **Equità e trasparenza** nelle assegnazioni grazie all'algoritmo *Round-Robin* basato sullo storico confermato.
* 🚫 **Zero sovrapposizioni o doppie assegnazioni**: controllo rigoroso degli impegni orari.
* 💰 **Abbattimento dei costi**: priorità assoluta alle risorse interne a costo zero prima del ricorso alle ore eccedenti a pagamento.
* 📝 **Esportazione pronta all'uso** per registro, bacheca e foglio firme giornaliero.

---

## ⚙️ Algoritmo di Assegnazione e Priorità (v4.0)

Per ciascuna ora scoperta individuata dall'incrocio tra orario generale e personale, il motore v4.0 applica la seguente gerarchia rigorosa:

| Priorità | Criterio di Copertura | Colore Tabella | Descrizione Funzionale |
| :---: | :--- | :---: | :--- |
| **1** | **Compresenza** *(Riq. 1)* | 🟩 Verde Acqua | Docente curricolare già presente nella stessa classe e ora (teoria/laboratorio, non impegnato in altro gruppo). Copertura interna immediata a costo zero. |
| **2** | **Compresenza Sostegno** *(Riq. 6)* | 🟪 Lilla / Viola | Docente di sostegno già assegnato alla stessa classe e presente a quell'ora (utilizzato prioritariamente a tutela della continuità didattica della classe). |
| **3** | **Docente Liberato da Classe Assente** | 🟨 Giallo Tenue | Docente (curricolare o sostegno) la cui classe è fuori sede per gite, visite guidate, PCTO o stage. |
| **4** | **Disposizione Oraria** *(Riq. 2)* | 🟦 Azzurro Chiaro | Docente con ora a disposizione (`D` / `DISP`) indicata nell'Orario Personale. Risorsa a costo zero utilizzata prima del potenziamento. |
| **5** | **Potenziamento (Round-Robin)** *(Riq. 4)* | 🟧 Arancione | Docente con ora di potenziamento. L'algoritmo bilancia equamente le supplenze tra i docenti disponibili in base allo storico. |
| **6** | **Ore a Pagamento (Round-Robin)** *(Riq. 5)* | 🟩 Verde Chiaro | Docente disponibile a svolgere ore eccedenti retribuite. Rotazione equa per distribuire le opportunità di supplenza. |
| **7** | **Classe Scoperta** | 🟥 Rosso Chiaro | Nessun sostituto disponibile. La riga evidenzia la classe scoperta per intervento della presidenza/collaboratori. |

---

## 📋 I 6 Riquadri Dati e Modelli Excel Ufficiali

L'applicazione include template Excel `.xlsx` precompilati e con guide operative integrate per tutti i 6 riquadri di caricamento dati:

| Riquadro | Denominazione | Colore UI | File Modello Excel | Descrizione Contenuto |
| :---: | :--- | :---: | :--- | :--- |
| **1** | **Orario Classi / Generale** | `#00695C` (Teal) | [`Modello_1_Orario_Classi.xlsx`](./Modello_1_Orario_Classi.xlsx) | Orario curricolare di tutte le classi e docenti (blocchi classe, ore 08:00..15:00, righe `Compr`). |
| **2** | **Orario Personale** | `#0277BD` (Blu) | [`Modello_2_Orario_Personale.xlsx`](./Modello_2_Orario_Personale.xlsx) | Orario individuale per cattedra (`DOCENTE [Nome]`), con classi e ore non didattiche (`D`, `R`, `POT`). |
| **3** | **Materia Alternativa** | `#6A1B9A` (Viola) | [`Modello_3_Materia_Alternativa.xlsx`](./Modello_3_Materia_Alternativa.xlsx) | Quadro orario dei docenti di attività alternativa all'IRC (coppie ORA/GIORNO con `CLASSE DOCENTE`). |
| **4** | **Potenziamento** | `#EF6C00` (Arancio) | [`Modello_4_Potenziamento.xlsx`](./Modello_4_Potenziamento.xlsx) | Docenti in potenziamento per fascia oraria e giorno, gestiti con rotazione Round-Robin. |
| **5** | **A Pagamento** | `#2E7D32` (Verde) | [`Modello_5_A_Pagamento.xlsx`](./Modello_5_A_Pagamento.xlsx) | Docenti disponibili per ore eccedenti retribuite (ore 08:00..15:00, cognomi separati da spazio). |
| **6** | **Docenti Sostegno** | `#D35400` (Terracotta) | [`Modello_6_Docenti_Sostegno.xlsx`](./Modello_6_Docenti_Sostegno.xlsx) | Orario settimanale dei docenti di sostegno assegnati alle classi, con riconoscimento automatico delle classi. |

---

## ✝️ Materia Alternativa e Religione Cattolica

L'applicazione gestisce in modo conforme alle norme scolastiche i 3 scenari dell'Insegnamento della Religione Cattolica (IRC) e delle Attività Alternative:

1. **Manca solo Religione (Alternativa presente)**: il programma cerca un sostituto per gli studenti avvalentesi e annota: `ALTERNATIVA: [Docente] (Non avvalentesi)`.
2. **Mancano sia Religione che Alternativa**: la classe viene accorpata e viene assegnato **un solo sostituto** per l'intero gruppo classe, evitando spreco di risorse.
3. **Manca solo Alternativa (Religione presente)**: il docente di religione fa lezione agli avvalentesi, mentre viene individuato un sostituto dedicato alla vigilanza dei soli studenti non avvalentesi.

---

## 🖥️ Nuova Interfaccia Grafica PySide6

* **Barra Laterale di Navigazione**: suddivisione ergonomica in sezioni:
  * 📅 **Oggi (Sostituzioni)**: postazione operativa quotidiana.
  * 🗂 **Orari e Dati (I 6 Riquadri)**: gestione orari con Drag & Drop ed editor CSV integrato.
  * 🕘 **Storico Prospetti**: consultazione, ripristino e ristampa dei piani confermati.
  * 📊 **Statistiche Assenze**: cruscotto KPI percentuali e monte ore.
* **Pannello Laterale «Alternative per l'Ora»**: cliccando su qualsiasi riga della tabella delle sostituzioni vengono mostrati istantaneamente tutti i docenti alternativi idonei con relativa motivazione, assegnabili con un solo clic.
* **Ordinamento Dinamico per Intestazione**: un clic sull'intestazione di colonna (*Classe*, *Ora*, *Situazione*, *Sostituzione*) riordina all'istante l'elenco in ordine naturale o alfabetico con freccia visiva (utile per visualizzare per orario, per classe o per nome del docente assente).
* **Modifica Diretta in Cella e Note Veloci**: doppio clic o <kbd>F2</kbd> per digitare annotazioni libere (es. *«LA CLASSE ESCE ALLE ORE 15,15»*), esportate fedelmente al 100% in Word, PDF ed Excel.
* **Selettore Data a Calendario**: impostazione automatica del giorno della settimana in base alla data scelta.
* **📆 Registro Assenze Plurigiornaliere e Supplenti (v4.6)**: inserimento unico di malattie/aspettative con data di rientro ed eventuale supplente nominato; pre-compilazione automatica del box *Docenti Assenti* al cambio data e interruzione automatica della sostituzione interna dalla data di presa di servizio del supplente (mantenendo il conteggio nelle statistiche assenze).
* **📝 Salva Bozza, Ricalcolo Incrementale e Colonna BLOCCO (v4.6)**: prepara il prospetto del giorno successivo già il pomeriggio prima senza alterare storico o banca ore; la nuova colonna **BLOCCO** mostra a colpo d'occhio lo stato di ogni riga con icone vettoriali ad alto contrasto (*Bloccata* con lucchetto chiuso blu / *Libera* con lucchetto aperto grigio, cliccabili con un clic). Tutte le modifiche manuali (sostituti scelti a mano, entrate/uscite anticipate) restano protette anche quando la mattina dopo si aggiungono gli ultimi assenti e si preme *PROCEDI*, con prenotazione automatica dei sostituti e avviso di conflitto se un sostituto in bozza si assenta.
* **⏱️ Registro Recupero Permessi Brevi — Art. 16 CCNL Scuola (v4.6)**: tracciamento automatico delle ore fruite con scadenza a fine dei **due mesi lavorativi successivi**, proposta automatica di `RECUPERO PERMESSO` con **criterio di contiguità oraria** (ora buca o ora adiacente, escludendo ore isolate e giorni liberi) e **priorità configurabile** (di default prima del Potenziamento e prima del Pagamento), scarico automatico alla conferma del prospetto, segnalazione scadenze ed export Excel.
* **⏩ Proposte Automatiche di Anticipo Ora (v4.3)**: segnala tramite avviso in barra ed elenco multi-classe (oltre che nel pannello laterale destro) i docenti della stessa classe previsti nelle ore successive (con priorità all'ultima ora per consentire l'uscita anticipata) che risultano liberi all'ora scoperta per *ora buca* o perché *iniziano le lezioni dopo*, applicabili con un solo clic.
* **4 Riquadri Giornalieri Simmetrici e Selettori Orari Dedicati (v4.2)**: *Docenti Assenti*, *Fuori Sede (Missioni)*, *Permessi Brevi* e *Classi Assenti*, perfettamente allineati, con scelta rapida *Tutto / Da-A ora* per missioni fuori sede e classi assenti (es. `VERDI 2 3`, `3AENO 4 5`). I docenti fuori sede vengono sostituiti nelle ore indicate senza incidere sulle statistiche delle assenze.
* **Drag & Drop**: possibilità di trascinare direttamente i file Excel o CSV sui 6 riquadri per caricarli al volo.

### 📸 Anteprima Schermate (Versione 4.0)

#### 1. Postazione Operativa Giornaliera — *Oggi (Sostituzioni)*
![Oggi (Sostituzioni)](./screenshots/1_oggi_sostituzioni.png)

#### 2. Gestione Orari e Archivi Scolastici — *Orari e Dati (I 6 Riquadri)*
![Orari e Dati (I 6 Riquadri)](./screenshots/2_orari_e_dati.jpg)

#### 3. Cruscotto Statistiche e Rendicontazione Assenze — *Statistiche Assenze*
![Statistiche Assenze](./screenshots/3_statistiche_assenze.png)

---

## 📋 Procedura Operativa Giornaliera

1. **Selezione Data**: Scegliere la data odierna o di domani dal calendario (il giorno della settimana si aggiorna in automatico).
2. **Inserimento Assenze**: Selezionare o digitare i docenti assenti (Box Rosso).
3. **Docenti Fuori Sede (Missioni/Incarichi)**: Inserire i docenti in servizio fuori sede per l'intera giornata o per singole ore (Box Blu/Indaco — esclusi dalle statistiche assenze).
4. **Permessi Brevi**: Inserire i docenti con permesso orario tramite selettore Da/A (Box Verde Acqua).
5. **Classi Assenti**: Selezionare le classi in gita, stage o attività parziali (Box Arancione), scegliendo *Tutto* per l'intera giornata oppure le singole ore (es. `3AENO 4 5`) per liberare i rispettivi docenti solo in quelle ore.
6. **Calcolo**: Cliccare sul pulsante **▶ PROCEDI (Calcola)** (scorciatoia `Ctrl/⌘ + Invio`).
7. **Verifica & Alternative**: Cliccare su qualsiasi riga per visionare nel pannello laterale i docenti disponibili e applicare eventuali modifiche con un clic.
8. **Conferma**: Cliccare su **✔ Conferma Prospetto Odierno** per salvare il piano nello storico e consolidare i contatori di equità.
9. **Esportazione**: Cliccare su **Stampa / PDF**, **Word** o **Excel** per generare i documenti ufficiali.

---

## 💾 Archivio Storico e Backup Automatici

* **Storico Prospetti**: ogni prospetto confermato viene memorizzato nella tabella `confirmed_plans` di SQLite con data, docenti assenti e sostituzioni assegnate.
* **Ricaricamento Rapido**: dallo Storico è possibile ricaricare in qualsiasi momento un prospetto passato nel pannello odierno per riesaminarlo o ristamparlo.
* **Backup Automatici**: il programma crea automaticamente copie di sicurezza del database (con rotazione degli ultimi 10 archivi) prima di importazioni, ripristini o azzeramenti.

---

## 📄 Esportazione e Stampe Ufficiali

* **Microsoft Word (`.docx`)**:
  * Modalità *A Colori*: evidenziazioni conformi all'interfaccia grafica per consultazione a schermo.
  * Modalità *Bianco e Nero*: ottimizzata per la stampa economica da bacheca con firme docenti.
* **Stampa / PDF**: impaginazione HTML conforme agli standard ministeriali, con logo istituzionale, data, giorno e prospetto ordinato.
* **Microsoft Excel (`.xlsx`)**: foglio di calcolo generato nativamente tramite `openpyxl` per statistiche e rendicontazione.

---

## 📁 Architettura del Progetto

```text
├── main.py                             # Entry point dell'applicazione (avvia PySide6)
├── requirements.txt                    # Dipendenze Python (PySide6, python-docx, openpyxl, ...)
├── alberghiero.png / alberghiero.ico   # Icone istituzionali dell'Istituto
├── app_icon.icns                       # Icona applicativa macOS
├── manuale_utente.html                 # Manuale utente HTML consultabile dall'applicazione
├── avvia_gestione.command              # Script di avvio rapido per macOS
├── Gestione Sostituzioni.spec          # Configurazione PyInstaller per build eseguibile
│
├── gestione_sostituzioni/              # Pacchetto applicativo principale
│   ├── qt_app.py                       # Finestra principale moderna in PySide6 (v4.0)
│   ├── qt_dialogs.py                   # Dialoghi ausiliari (Editor tabellare, About, Guida, ...)
│   ├── app.py                          # Interfaccia classica Tkinter (modalità compatibilità --tk)
│   ├── config.py                       # Configurazione centralizzata, colori e costanti v4.0
│   ├── data_manager.py                 # Parser CSV/Excel dei 6 riquadri con ore a disposizione
│   ├── database.py                     # Gestore persistenza SQLite3, storico prospetti e backup
│   ├── engine.py                       # Motore algoritmico gerarchico v4.0 a 7 livelli con alternative
│   ├── exporters.py                    # Esportatori DOCX, XLSX e PDF/HTML sicuri
│   ├── utils.py                        # Normalizzazione classi, matching rigoroso e slug docenti
│   └── logging_config.py               # Configurazione avanzata del logging su file e console
│
├── Modello_1_Orario_Classi.xlsx        # Modello Excel Riquadro 1 (Orario Classi)
├── Modello_2_Orario_Personale.xlsx     # Modello Excel Riquadro 2 (Orario Personale)
├── Modello_3_Materia_Alternativa.xlsx  # Modello Excel Riquadro 3 (Materia Alternativa)
├── Modello_4_Potenziamento.xlsx        # Modello Excel Riquadro 4 (Potenziamento)
├── Modello_5_A_Pagamento.xlsx          # Modello Excel Riquadro 5 (Ore a Pagamento)
├── Modello_6_Docenti_Sostegno.xlsx     # Modello Excel Riquadro 6 (Docenti Sostegno)
│
└── tests/                              # Suite di test automatizzati (108 test superati)
    ├── test_v4_features.py             # Test specifici novità v4.0 (matching classi, backup, QtApp)
    ├── test_engine.py                  # Test del motore di calcolo sostituzioni
    ├── test_data_manager.py            # Test dei parser CSV ed Excel
    ├── test_database.py                # Test persistenza SQLite e statistiche
    └── test_utils.py                   # Test utilità e normalizzazione
```

---

## 🚀 Installazione e Avvio

### Prerequisiti
* Python 3.10 o superiore.
* Sistema operativo: macOS o Windows.

### 1. Creazione ambiente virtuale (consigliato)
```bash
python3 -m venv venv
source venv/bin/activate       # Su macOS / Linux
# venv\Scripts\activate        # Su Windows
```

### 2. Installazione delle dipendenze
```bash
pip install -r requirements.txt
```

### 3. Avvio dell'applicazione
```bash
python3 main.py
```
*(Su macOS è possibile fare doppio clic su `avvia_gestione.command`)*

> Per avviare per confronto la vecchia interfaccia classica Tkinter è sufficiente passare il flag `--tk`:
> ```bash
> python3 main.py --tk
> ```

---

## 📜 Licenza
Distribuito per uso amministrativo scolastico. Tutti i diritti riservati © 2026 Mario Carta.
