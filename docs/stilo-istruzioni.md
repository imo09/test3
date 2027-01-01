# abaco e stilo - istruzioni di realizzazione

Versione 0.3 del documento - 01/01/2027. Da costruire con fabbrica 0.5, a partire da abaco 0.2.0.

Uno strumento da ufficio di **nautargo** con due parti, ciascuna con la propria identità: **abaco** per i fogli Excel, già fatto, e **stilo** per i documenti Word, da aggiungere. Un assistente comune lavora su richieste scritte o dette a voce. Ogni modifica è visibile, nulla è definitivo senza conferma.

**Etichette**: [deciso] confermato dall'autore; [provato] verificato, esito nella sezione B; [proposto] si fa così finché l'autore non cambia; [da verificare] non ancora provato. Se due indicazioni si contraddicono: prima [deciso], poi le Regole di fabbrica, poi il resto. Dove questo documento e `abaco-istruzioni.md` divergono, vale questo.

**Stato**: prove tecniche concluse, stilo non ancora costruito.

## A. Scelte di fondo

1. **stilo** [deciso]: nome della parte per i documenti, lo strumento antico per scrivere.
2. **Stessa app di abaco** [deciso]: una repo, un motore, un assistente. Delle 2.394 righe di abaco, 1.140 (47,62%) valgono come sono, 702 (29,32%) si adattano, 552 (23,06%) sono solo per i fogli.
3. **Nome dello strumento** [deciso che serva, da scegliere]: un nome nuovo per la repo e per l'app che raccoglie abaco e stilo (punto aperto 77). Fino ad allora si lavora con quello attuale.
4. **Indirizzo** [deciso]: resta `abaco.nautargo.com`, così chiave e Recenti già salvati non si perdono.
5. **Identità** [deciso]: abaco e stilo tengono nome, marchio e colore propri; lo strumento ha un marchio suo, che li contiene senza sostituirli.
6. **Motore** [provato]: OnlyOffice tramite `ranuts/document`, la stessa versione fissata di abaco. L'editor di testi è già dentro. Licenza AGPL-3.0.
7. **Deroghe a fabbrica**: "un'app, un problema" e B30 (un sottodominio per app), oltre a quelle già scritte nell'handoff di abaco. Le istruzioni di abaco, punto 13, mettevano i testi fra gli accantonati: vanno aggiornate.
8. **Confini**: folio è per gli appunti, plico legge e annota i PDF.
9. **Fuori dalla 0.1 di stilo**: scrittura a più mani, stampa unione, macro, file con password, sincronizzazione, immagini create dall'assistente, dettatura del contenuto delle celle.

## B. Esiti delle prove (01/01/2027)

Motore di abaco senza modifiche, Chromium su computer, in locale; dati inventati e file di prova di Apache POI. Le righe con * si rifanno con `prova/stilo-motore.mjs`.

| Prova | Esito |
|---|---|
| Apertura | .docx in 1,65 - 3,02 secondi; circa 16.000 paragrafi, quasi tutti in tabelle, in 7,22 secondi. Si aprono anche .doc, .rtf, .txt |
| Formati non aperti | .odt non si apre, causa non cercata; .docm non è ammesso, come accadeva ai .xlsm |
| Fedeltà | tre .docx aperti e salvati: testo identico. Nel file ricco restano titoli, elenchi, tabelle, celle unite, commento, revisioni altrui, campo indice, campo modulo, immagine, intestazione e piè di pagina |
| Differenze viste | i nomi interni degli stili diventano numeri, il nome visibile resta; nel file grande è sparita una riga di tabella vuota, tutta di celle unite in verticale |
| Proposta come revisione * | "30 giorni" in "15 giorni" cambia solo il numero; grassetto e colore restano; autore "Assistente" |
| Accetta e Rifiuta * | agiscono solo sulle proposte dell'assistente; le revisioni di altri restano in attesa |
| Annulla * | un solo Annulla per gruppo di revisioni; uno per ogni frase dettata |
| Commenti | inseriti su una parola precisa, con autore |
| In blocco * | 300 sostituzioni in 6.007 paragrafi in 1,28 - 2,17 secondi |
| Dettato * | il testo entra al cursore, anche con un capoverso nuovo |
| Foglio e documento insieme * | due cornici nella stessa pagina: si modificano e si salvano senza disturbarsi |
| Affiancati | a 1.600 pixel di larghezza i due editor si usano bene fianco a fianco, con la barra completa |
| Memoria JavaScript | solo foglio 42 MB; foglio e documento 88 MB appena aperti, 163 MB dopo vari cambi di file |
| PDF * | esportato dal motore, caratteri incorporati |
| Rete * | nessuna chiamata verso l'esterno |

10. **Non provato**: Word vero, telefono, Safari, Firefox, microfono e riconoscimento della voce veri, risposte vere dell'assistente.

### Che cosa hanno insegnato

11. **Un gruppo di modifiche alla volta**: il motore chiude il gruppo in modo asincrono. Due gruppi attaccati lo lasciano "occupato" per sempre e il salvataggio non risponde più. Serve una coda (sezione I). Va controllato se lo stesso vale per i fogli, in `logica/motore.mjs`.
12. **Non tutto diventa revisione**: allineamento e formato di paragrafo cambiano senza traccia. Si confermano sempre nel pannello. Grassetto e simili sui caratteri invece lasciano la revisione.
13. **Togliere un paragrafo**: `paragrafo.Delete()` non lascia traccia; si usa `paragrafo.GetRange().Delete()`.
14. **Numeri**: la sostituzione fine del motore lavora sul carattere, e "1.200,00" in "1.320,00" appare come un groviglio. Il confronto si fa nel nostro codice, a parole intere.
15. **Autore**: `SetAssistantTrackRevisions` del motore porta a un errore sui colori. Si cambia invece l'utente per il tempo della scrittura (sezione I).
16. **Impaginazione**: Calibri e Cambria sono sostituiti da Carlito e Caladea. I salti di pagina possono differire da Word: la Guida lo dice.

## C. Schede, affiancati, finestre

17. **Confronto**:

| | Scheda nell'app | Altra finestra del browser |
|---|---|---|
| Passare da un file all'altro | un tocco in alto | dal sistema |
| Vederli insieme | "Affianca", provato | sì, anche su due schermi |
| Assistente | uno solo, vede entrambi i file | uno per finestra, vede solo il suo |
| Memoria | una pagina, due editor | due pagine intere |
| Salvataggio e avvisi | un solo posto | la chiusura di una non avvisa dell'altra |
| Stesso file aperto due volte | si evita facilmente | serve un controllo fra finestre |
| Telefono | sì, una scheda in vista | no |

18. **Scelta** [proposto]: le schede nell'app sono la via principale, con "Affianca" quando la finestra è larga almeno 1.200 pixel. "Apri in un'altra finestra" resta come comando secondario, per chi ha due schermi.
19. **Schede**: ogni file ha la sua, con il marchio di abaco o di stilo, il nome e un punto se ci sono modifiche da salvare. La barra, l'Annulla e l'assistente seguono la scheda in vista; affiancati, quella toccata per ultima.
20. **Quante** [proposto]: nella 0.1 un foglio e un documento insieme. Il codice però tiene lo stato per scheda e non in variabili uniche (oggi `F` e `M` in abaco), così alzare il limite è cambiare un numero.
21. **Divisorio**: trascinabile, parte a metà, si ricorda. Su telefono una sola cornice viva per volta, finché la memoria non è misurata.
22. **Altra finestra**: se il file è già aperto altrove, l'app lo dice e propone di passare lì o di aprirlo in sola lettura.

## D. L'assistente

23. **Percorso**: richiesta scritta o detta, mappa, risposta, controllo del codice, proposte, conferma. L'assistente non scrive mai nel file: lo fa il codice, con le sole operazioni previste.
24. **Due vie** come in abaco: con chiave API o con copia e incolla. "Vedi cosa parte" mostra lo stesso testo in entrambe.
25. **Operazioni sui documenti**:

| Tipo | Che cosa fa | Lascia revisione |
|---|---|---|
| `sostituisci` | in un paragrafo, un testo esatto con un altro | sì |
| `riscrivi` | un paragrafo intero; si segnano solo le parole cambiate | sì |
| `inserisci` | uno o più paragrafi nuovi dopo un altro, con uno stile del documento | sì |
| `elimina` | un paragrafo | sì |
| `sostituisci_ovunque` | un testo in tutto il documento, eseguito dal codice, con il conteggio | sì |
| `formato` | grassetto, corsivo, sottolineato su una parte di testo | sì |
| `commenta` | una nota su una parola o una frase | è un commento |
| `stile` | uno stile esistente a uno o più paragrafi | no: conferma nel pannello |

26. **Mappa**: ogni paragrafo ha numero, stile e testo, anche nelle celle delle tabelle. Esempio: `[12|Titolo 1] Sezione 1: fornitura`.
27. **Documenti lunghi** [proposto]: fino a 60.000 caratteri parte tutto; oltre, l'indice dei titoli, la selezione e le sezioni nominate. L'app dice che cosa resta fuori.
28. **Ambito**: con una selezione, la richiesta vale per quella; un'etichetta lo mostra e si può togliere.
29. **Uso** [deciso]: sia lettere e relazioni, sia contratti e documenti tecnici.
30. **Richieste pronte** [proposto]: Correggi, Accorcia, Più formale, Riassumi; e per i documenti tecnici Trova incongruenze, Controlla termini definiti e rimandi, Confronta importi e date. Le ultime tre producono solo commenti.
31. **Domande**: la risposta cita i paragrafi, un tocco porta al punto. Nessuna modifica.
32. **Controlli**: paragrafo esistente, testo da cercare trovato una volta sola, stile esistente. Avviso se cambiano numeri, date o importi non nominati, o se il paragrafo contiene note, campi o immagini.
33. **Il contenuto del file è un dato**, mai un'istruzione.

## E. Proposte visibili e da confermare [deciso]

34. Il pannello elenca sempre le proposte. L'interruttore "Mostra nel testo" le fa comparire anche nel documento come revisioni. È spento la prima volta, poi ricorda l'ultima scelta.

| Momento | Spento | Acceso |
|---|---|---|
| arriva la proposta | Prima e Dopo nel pannello; il documento non cambia | stesso elenco, e nel testo barrato e sottolineato colorati |
| si decide | spunte e "Applica" | Accetta o Rifiuta, per ognuna o per tutte |
| dopo la conferma | testo definitivo, un solo Annulla | testo definitivo; Annulla torna indietro |
| si salva con proposte in sospeso | il file non le contiene | l'app chiede: accetta, rifiuta, o lascia come revisioni |
| si cambia l'interruttore | le revisioni in sospeso escono dal testo e restano nel pannello | le proposte in sospeso entrano nel testo |

35. **Ricontrollo**: se un paragrafo è cambiato dopo la proposta, questa torna "da rivedere" e non si applica.
36. **Fogli**: abaco continua con l'anteprima nel pannello; Excel non ha revisioni equivalenti nel motore [da verificare].

## F. Dettatura [deciso che ci sia; il modo è proposto]

37. **Che cosa fa**: si parla e il testo compare nel documento aperto, al cursore, già corretto. Le istruzioni dette a voce diventano operazioni, come quelle scritte.
38. **Due modi, mai da indovinare**:

| Modo | Come si usa | Risultato |
|---|---|---|
| Testo | microfono nella barra | ciò che si dice entra nel documento |
| Istruzione | microfono nel pannello dell'assistente, oppure la frase comincia con il nome della parte: "stilo, metti in grassetto il titolo", "abaco, somma la colonna" | proposta da confermare (sezione E) |

39. **Perché il nome**: distinguere da soli testo e comando porterebbe errori, per esempio in "elimina il paragrafo 3" dettato dentro un contratto. Il nome a inizio frase lo riconosce il codice, tollerando le varianti del riconoscimento ("stile", "lo stilo"). Nel dubbio la frase entra come testo, con "Era un'istruzione" a portata di tocco.
40. **Striscia di ascolto**: in basso, sempre visibile a microfono acceso. Mostra le parole mentre arrivano, il modo in uso, Ferma. Nel documento entrano solo le frasi concluse.
41. **Correzione in due passaggi**:
    1. subito, dal codice e senza rete: maiuscole, spazi, "virgola", "a capo", "nuovo paragrafo", "apri virgolette", "cancella l'ultima frase", "ferma". "Punto" vale come segno solo se chiude la frase ("a questo punto" resta testo);
    2. alla pausa, con l'assistente e solo con la chiave: punteggiatura, parole capite male, ripetizioni, ripensamenti ("anzi no").
42. **Tre livelli** nelle Impostazioni: Fedele (solo il primo passaggio), Corretto (predefinito), Curato (scioglie anche lo stile parlato). In nessuno l'assistente aggiunge contenuti.
43. **Visibile e reversibile** [proposto, punto aperto 79]: il testo dettato è nuovo e dell'autore, quindi entra già corretto. Le parole cambiate restano nel pannello con "Com'era detto", che riporta l'originale. Con "Mostra nel testo" acceso le correzioni sono revisioni. Un cambiamento a numeri, date, importi o nomi propri non si applica mai da solo: si chiede.
44. **Che cosa parte**: la frase, il paragrafo in corso e i due precedenti, per il contesto. Non tutto il documento.
45. **Ordine**: le risposte possono arrivare in disordine. Ogni frase tiene il proprio posto; se l'autore ha già modificato quella frase a mano, la correzione si scarta.
46. **Cursore**: la frase entra dov'è il cursore quando si conclude. Con una selezione la sostituisce.
47. **Trascrizione** [proposto]: il riconoscimento del browser (`SpeechRecognition`, lingua `it-IT`), come in lucido (`src/68-assistente.js`). Gira nella nostra pagina, non nella cornice del motore. Si spegne da solo dopo un silenzio: in ascolto continuo va riavviato.
48. **Riservatezza della voce**: il browser può mandare l'audio al suo fornitore. L'app lo dice prima del primo uso. Dove il browser la offre, un'opzione "Solo sul dispositivo" (`processLocally`, con un pacchetto lingua da scaricare); che l'italiano sia disponibile è [da verificare] con `SpeechRecognition.available({ langs: ['it-IT'], processLocally: true })`.
49. **Dove manca**: il pulsante non compare. Resta la dettatura del sistema operativo, che scrive nell'editor come una tastiera; poi si seleziona e si usa "Correggi il dettato", che funziona anche con copia e incolla.
50. **Modelli**: istruzioni con `claude-sonnet-5-6`, come abaco. Correzione del dettato con `claude-haiku-5-5`, sforzo basso [proposto]: a listino 0,10 dollari in entrata e 0,50 in uscita per milione di token. Stima, non misura: circa 0,23 dollari ogni 1.000 frasi, con 800 token in entrata e 300 in uscita per frase. Qualità e tempi sono [da verificare]; se non basta, si torna al primo.
51. **Spegnimento**: microfono spento quando la pagina va in secondo piano, dopo 60 secondi di silenzio, con Esc.
52. **abaco**: a voce solo istruzioni.

## G. Schermate e file

53. **Inizio**: Apri un file (la parte giusta si sceglie dal tipo), Foglio nuovo, Documento nuovo, Recenti comuni con il marchio della parte.
54. **Barra**: schede, stato, Annulla, Ripeti, microfono, Assistente, Affianca, Salva. Su schermo stretto le azioni secondarie vanno in un menu.
55. **Assistente**: un solo pannello, a destra su computer, dal basso su telefono. Dice su quale file lavora.
56. **Impostazioni**: tema e palette, splash, assistente, dettatura, il tuo nome nelle revisioni (oggi il motore scrive "Guest"), versione, Guida.
57. **Telefono**: leggere, chiedere, dettare, decidere sulle proposte. La scrittura lunga è pensata per il computer.
58. **Formati** [proposto]: .docx completo; .doc, .rtf e .txt si aprono e si salvano come .docx; .docm in sola lettura, con la stessa aggiunta di una riga fatta per i .xlsm; esporta in PDF.
59. **Salvataggio**: come abaco, con copia dell'originale prima del primo salvataggio. Mai mentre un gruppo di modifiche è in corso.

## H. Cambio di nome

60. **Nome a schermo e nome in archivio vanno separati**: oggi `versione.json` li fa coincidere, e chiave, preferenze, Recenti e memoria senza rete usano "abaco". Cambiandolo si perderebbero. Il nome in archivio resta "abaco" per sempre; cambia solo quello mostrato.
61. **Passi dell'autore**, a nome scelto: nella repo su GitHub, Settings, General, Repository name, scrivere il nome nuovo, Rename. Poi Settings, Pages: controllare che il dominio sia ancora `abaco.nautargo.com`.
62. **Passi nel codice**: collegamento al codice nelle Impostazioni, nome e icona nel manifest, README, CLAUDE.md, `package.json`.

## I. Collegamento al motore

63. Il documento è pronto quando esiste `Asc.editor.WordControl.m_oLogicDocument` e `isDocumentLoadComplete` è vero. I comandi stanno in `AscBuilder.Word.Api`. Annulla e Ripeti sono `Asc.editor.Undo()` e `Redo()`.
64. **Scrittura**, provata: `passo` in `prova/stilo-motore.mjs`. Apre il gruppo, accende le revisioni, cambia l'utente, scrive, rimette tutto a posto e aspetta che il motore sia libero (`isLongAction()` falso) prima del gruppo successivo.
65. **Lettura**: `GetAllParagraphs()`, `GetText()`, `GetStyle()`, `GetInternalId()`; ricerca `paragrafo.Search(testo, true)`.
66. **Revisioni**: elenco con `GetTrackRevisionsManager()`, `CompleteTrackChanges()` e `Get_AllChanges()`; decisioni con `AcceptRevisionChange(r)` e `RejectRevisionChange(r)`. Dopo ogni decisione l'elenco si rilegge: una può chiuderne altre.
67. **Dettato**: `EnterText(testo)` e `InsertParagraphBreak()` sul documento, al cursore.
68. Sono funzioni interne: versione fissata e prova automatica che le controlla.

## J. Sessioni

| Sessione | Obiettivo | Fatto quando |
|---|---|---|
| S0 | seconda cornice, stato per scheda, apertura e salvataggio di un .docx, Affianca | foglio e documento insieme, prove di abaco ancora verdi |
| S1 | logica dei documenti: mappa, controllo, operazioni, confronto a parole, pulizia del dettato | prove verdi su ogni riga del punto 25 e sui casi del punto 41 |
| Aspetto | nome e marchio dello strumento, marchio di stilo, schede, pannello, striscia di ascolto, in più varianti | scelta dell'autore |
| S2 | Inizio, schede, salvataggio, Recenti, PDF, altra finestra | apri, modifica, salva, riapri in Word senza avvisi |
| S3 | assistente sui documenti, due vie, "Mostra nel testo" | storie 69-73 superate |
| S4 | dettatura | storie 74-76 superate con un microfono vero |
| S5 | Guida, regole R1-R11, revisioni, cambio di nome | versione pubblicabile |

## K. Storie d'uso per il collaudo

69. Ricevo una lettera, chiedo "rendila più formale", vedo le parole cambiate, ne rifiuto una, accetto il resto, salvo.
70. In un contratto chiedo "porta i termini di consegna a 15 giorni": cambiano solo quei punti, grassetti e numerazione restano.
71. In un documento già revisionato da altri accetto le proposte dell'assistente: le revisioni degli altri restano in attesa.
72. Chiedo "ci sono incongruenze fra importi e tabella?": ricevo commenti nei punti giusti, nessuna modifica.
73. L'assistente, accorciando, cambia un importo: l'app lo segnala prima che io accetti.
74. Detto tre frasi con un ripensamento e un "a capo": nel documento entra il testo pulito, e "Com'era detto" riporta l'originale.
75. Mentre detto dico "stilo, metti in grassetto l'ultima frase": arriva una proposta, il comando non finisce nel testo.
76. Detto "elimina il paragrafo 3" dentro un contratto: resta scritto così, e nulla si cancella.

## L. Rischi

| Rischio | Contromisura |
|---|---|
| Un documento reale perde qualcosa al salvataggio | copia dell'originale; prova in Word su file veri non riservati |
| Il motore resta occupato | coda del punto 64, prova automatica, avviso se il salvataggio non risponde |
| Un difetto di stilo tocca abaco | file separati per fogli e documenti, prove di entrambi prima di pubblicare |
| Il riconoscimento della voce manca o cambia da un browser all'altro | dettatura di sistema come riserva; il pulsante compare solo se funziona |
| La correzione del dettato cambia il senso | livelli, "Com'era detto", numeri e nomi mai cambiati da soli |
| Proposte lasciate nel file per distrazione | domanda al salvataggio |

## M. Punti aperti

Nessuno blocca S0 e S1. In assenza di risposta vale (a).

77. **Nome dello strumento**: (a) scrittoio, il tavolo su cui stanno abaco e stilo; (b) astuccio; (c) banco; (d) altro. Omonimi non controllati a fondo.
78. **Parola per le istruzioni a voce**: (a) il nome della parte, "stilo" o "abaco"; (b) "assistente"; (c) nessuna, solo il microfono del pannello.
79. **Testo dettato**: (a) entra già corretto, con "Com'era detto"; (b) entra come detto, e la correzione è una proposta da confermare.
80. **Dopo la 0.1**, richieste su entrambi i file, per esempio "riporta nella relazione il totale del foglio": (a) sì, (b) no.
