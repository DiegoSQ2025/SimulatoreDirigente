# HISTORY — Simulatore Dirigente CCNL Terziario

Registro cronologico di ciò che è stato fatto, delle decisioni prese, delle fonti consultate e di ciò che resta aperto. Documento anonimo: non contiene nomi di persone né importi di cedolini reali. Stato attuale e regole in sintesi: [RIEPILOGO_PROGETTO.md](RIEPILOGO_PROGETTO.md). Istruzioni operative: [AGENTS.md](AGENTS.md).

---

## Convenzioni

- **Regola dati**: nel repository contano solo le regole. Importi di cedolini reali non vanno pubblicati; i test nuovi usano casi inventati.
- **Regola fonti**: ogni dato normativo o fiscale va controllato su una fonte e la fonte va riportata.
- **Tre motori sincronizzati**: Python (`py_calc` nei test), Excel (generato da `build_payslip.py`) e HTML (JavaScript). Ogni modifica va applicata a tutti e tre.
- **Verifica**: `python3 test_simulatore.py` e `node test_html.js` devono chiudersi con «TUTTI I TEST PASSATI».

---

## Cronologia

### 27/11/2026 — `59024dd` · Esportazione PDF / stampa
Tasto «Esporta in PDF / Stampa» nell'HTML: stampa nativa con layout dedicato (data, parametri inseriti, KPI, tre tabelle). Nessuna dipendenza, funziona offline. Suite HTML a 81 controlli.

### 11/12/2026 — `882fd07` · Correzione detrazione art. 13 TUIR
- **Errore trovato**: il simulatore applicava una detrazione tra 50.000 e 75.000 € di reddito. L'art. 13 TUIR dà 0 sopra 50.000 €; la soglia di 75.000 € appartiene all'art. 16-ter.
- **Correzione** applicata in Python, Excel e HTML, con test sui casi soglia.

### 11/12/2026 — `25819e9` · CFMT, fringe nella base IVS, etichette, avviso 2027-2028
- **Formazione dirigente (CFMT)**: portata a 148 €/anno (12,33 €/mese) dal CCNL (accordo 5/11/2025, art. 4 bis, ancora «ipotesi di accordo»). I cedolini reali mostravano ancora 10,83 €/mese: i benchmark storici usano 10,83.
- **Fringe auto nella base IVS**: inclusa di default (decisione dell'utente), con casella per escluderla. Base: INPS circ. 106/2023 par. 9 (il valore convenzionale dell'auto è base contributiva).
- **SMM 2016** (350 €/mese): trattato come voce separata, aggiuntiva al minimo e assorbibile.
- **Avviso** sugli anni 2027-2028: usano i parametri 2026.
- Sezione del README «Punti non verificati su fonte primaria».

### 11/12/2026 — `28fe64c` · Imponibile IRPEF come nei cedolini reali
- **Regola ricavata da due cedolini di novembre 2026** (dirigenti dello stesso CCNL), riconciliata al centesimo: imponibile = competenze − IVS − IVS agg. − Negri − FASDAC dirigente − formazione + Pastore a carico azienda (392,20 €/mese). Fringe sotto soglia e rimborsi spese restano fuori.
- **Tre caselle** (attive di default) in HTML ed Excel: FASDAC dedotto, formazione dedotta, Pastore azienda in imponibile.
- **Verifica incrociata su 6 scenari e 4 motori** (calcolo indipendente, Python, Excel tramite `formulas`, HTML tramite jsdom): netto annuo concorde entro 0,005 €. Confronto con il calcolatore online irpef.info: IRPEF concorde; l'addizionale regionale online usa un'aliquota unica e non i scaglioni regionali, quindi non è confrontabile.
- **Anonimizzazione**: il blocco di test che usava importi dei cedolini è stato sostituito da un caso inventato (competenze 7.210 €/mese) con aritmetica indipendente e test degli interruttori. Tolti dal README gli importi di un caso reale.
- **Effetto di ordine di grandezza** (caso inventato, RAL 100.940 €): imponibile +3.699,32 €, IRPEF +1.590,71 €, netto annuo −1.747 € rispetto al modello senza le tre regole. Il Pastore a carico azienda è reddito figurativo che pesa più di FASDAC e formazione messi insieme.

### 11/12/2026 — `1f381b4` · Soglia di esenzione del fringe e casella «Almeno 1 figlio a carico»
- **Regola**: fringe annuo (mensile × 12) entro 1.000 € (2.000 € con almeno un figlio fiscalmente a carico) → fuori da imponibile IRPEF e base IVS. Oltre la soglia, anche di 1 €, l'intero importo è imponibile (e in base IVS se la casella è attiva).
- **Implementazione**: parametro `figli` in Python, casella nell'HTML, riga di input, due soglie in *Parametri* e cella calcolata «Fringe imponibile (mensile)» in Excel. Il Fondo EST non è modellato (scelta dell'utente).
- **Test**: quattro casi nuovi su Python-contro-Excel e verifiche ai limiti delle soglie (166/167 €/mese con figlio, 83/84 senza), più i controlli HTML. Totale suite Python: 22 casi, 704 confronti, 19 soglie, 59 verifiche benchmark.
- **Conferma dai cedolini**: due cedolini di dirigenti con figli a carico (fringe annuo sotto 2.000 €) mostrano il fringe fuori da imponibile e base IVS, in linea con la regola. Resta non dimostrato il caso senza figli con fringe oltre 1.000 €.

### 11/12/2026 — Documentazione
Aggiunti `HISTORY.md` e la sezione «Stato al 11/12/2026» in `RIEPILOGO_PROGETTO.md`. Rimossi dal repository nome e identificativi di persone e il codice azienda di un cedolino.

---

## Decisioni dell'utente

| Tema | Decisione |
|---|---|
| Formazione CFMT | 148 €/anno dal CCNL |
| Fringe auto e IVS | incluso nella base IVS, con casella per escluderlo |
| SMM 2016 | incluso come voce separata di 350 €/mese; il superminimo individuale si riduce di conseguenza |
| FASDAC | dedotto dall'imponibile, come nei cedolini reali |
| Fondo EST | non considerato |
| Soglia fringe | casella per almeno un figlio a carico |
| Dati nel repository | solo regole; nessun importo di cedolini reali nelle verifiche nuove |

---

## Fonti consultate

- **INPS circ. 6/2026**: primo scaglione 56.224 €, massimale 122.295 €, aliquota 9,19% + 1% (<https://ascom.bo.it/wp-content/uploads/2026/02/Allegato-1-CIRCO-23-26_Circolare-INPS-n.-6-del-30-01-2026.pdf>).
- **INPS circ. 106/2023 par. 9**: valore convenzionale dell'auto come base contributiva; l'estensione ai soglie 2025-2027 è per analogia.
- **CCNL dirigenti Terziario**: accordo di rinnovo 5/11/2025 (<https://www.ucer.camcom.it/api/amministrazione-trasparente/personale/pdf/20251105_accordo-rinnovo-ccnl-dirigenti.pdf>) e pagina Manageritalia sul contratto.
- **Associazione Pastore**: regime fiscale di quota azienda e dirigente (<https://www.associazionepastore.it/azregime>).
- **Art. 51 c. 2 lett. a TUIR** (contributi di assistenza sanitaria, tetto 3.615,20 €): presentazione Assolombarda (<https://www.assolombarda.it/servizi/fisco/documenti/presentazione-m-cortese>) e Agenzia delle Entrate, risposta 491/2020 (<https://informazionefiscale.it/IMG/pdf/risposta_n._491_del_21_ottobre_2020.pdf>).
- **Soglie fringe 2025-2027** (L. 207/2024 art. 1 c. 390; confermate dalla legge di bilancio 2026): <https://www.fiscoetasse.com/new-rassegna-stampa/3355-fringe-benefit-2026-regole-confermate-novita-facsimile.html>, <https://www.leggioggi.it/fringe-benefit-2026-detassati-fino-a-2-mila-euro/>, <https://www.mysolution.it/lavoro/informazioni/news/2026/06/08/mod.-7302026-e-fringe-benefit-soglie-di-esenzione-da-monitorare/>.
- **Non raggiungibile dall'ambiente**: sito FASDAC (fasdac.it).

---

## Attività collegate fuori dal repository (anonime)

- **Lettere di smart working** per due società del gruppo (94 e 18 lavoratori), in Word e PDF con riepilogo Excel, secondo il modello fornito.
- **Revisione della lettera di nomina a dirigente** con decorrenza 1/1/2027 e dei relativi calcoli retributivi.
- **Bozza della lettera di nomina** con campi evidenziati da compilare; nessun articolo del CCNL citato nel testo e riferimenti da verificare sul testo contrattuale.
- **Simulazioni di prova** su più scenari per la verifica dei calcoli. Gli importi non sono riportati in questo documento.

---

## Punti aperti

1. **Deducibilità di FASDAC e formazione**: dimostrata solo dai cedolini, non da un testo ufficiale. Da confermare col consulente.
2. **FASDAC a carico azienda**: aliquota per il dirigente in servizio e se, sommata alla quota del dirigente, supera 3.615,20 € a conguaglio (circa +450 € di imposte se così fosse).
3. **Fringe oltre soglia da parte del gestionale**: manca un cedolino di un dirigente senza figli con fringe sopra 1.000 €, oppure il cedolino di dicembre con il conguaglio.
4. **Pastore a carico azienda**: 392,20 €/mese dei cedolini contro 4.856,45 €/anno della tabella ufficiale.
5. **SMM 2016** per i dirigenti nominati dopo la firma: data di decorrenza non leggibile nel testo disponibile.
6. **Parametri 2027-2028**: usati quelli 2026 finché non escono le nuove circolari e leggi.
7. **Non modellati**: Fondo EST, «Ente Bil. Comm non isc. 0,30%», detrazione per assunti a metà anno, somma di più benefit nella soglia del fringe.
8. **Benchmark storici nei test** (`ced.01`, `ced.03`, `SIM27`): contengono importi di cedolini reali già presenti nella cronologia. Da sostituire con valori inventati per un repository del tutto anonimo; il benchmark `ced.01` va inoltre allineato con «figli = sì».
9. **Cronologia Git**: un vecchio commit (`882fd07`) contiene ancora un nome in un'etichetta di test. Rimuoverlo dallo storico richiede una riscrittura con push forzato, da decidere esplicitamente.
