# stilo - istruzioni di realizzazione

Versione 0.1 del documento - 01/01/2027. Da costruire con fabbrica 0.5. "stilo" è un nome provvisorio (punto 1).

App **nautargo** per aprire, scrivere e correggere documenti Word: si chiede a parole, le modifiche appaiono nel testo come revisioni, si accettano o si rifiutano una per una.

**Etichette**: [deciso] confermato dall'autore; [provato] verificato, esito nella sezione C; [proposto] si fa così finché l'autore non cambia; [da verificare] non ancora provato.

**Stato**: prove tecniche concluse, nessuna app ancora costruita.

## A. Scelte di fondo

1. **Nome** [proposto]: stilo, lo strumento antico per scrivere, accanto ad abaco e lucido. Omonimi non controllati.
2. **Motore** [proposto, provato]: lo stesso di abaco, OnlyOffice tramite `ranuts/document`, stesso commit. L'editor di testi è già dentro: non si aggiunge nulla.
3. **App separata da abaco** [proposto]: repo e sottodominio propri, `stilo.nautargo.com`. Motivi: un'app per un problema, archivi separati (B30), il foglio non rischia regressioni. Costo: il motore è pubblicato due volte, circa 458 MB ciascuna, entro il limite di 1 GB di GitHub Pages.
4. **Codice in comune** [proposto]: si parte copiando abaco (guscio, cornice, Recenti, copie dell'originale, chiave, due vie dell'assistente). Una libreria condivisa si valuta solo se le due copie cominciano a divergere.
5. **Licenza** [conseguenza del motore]: AGPL-3.0 con codice pubblico, come abaco.
6. **Nota**: le istruzioni di abaco, punto 13, mettevano fra gli accantonati un editor leggero per i testi. Questo progetto lo riapre con un editor completo.

## B. Confini

7. **folio** è per gli appunti, **plico** legge e annota i PDF, **abaco** lavora sui fogli. stilo lavora solo su documenti di testo e restituisce file Word.
8. **Fuori dalla 0.1**: scrittura a più mani, stampa unione, macro, file con password, sincronizzazione, immagini create dall'assistente.

## C. Esiti delle prove (01/01/2027)

Motore di abaco costruito senza modifiche, Chromium su computer, in locale. File con dati inventati e file di prova di Apache POI.

| N. | Prova | Esito |
|---|---|---|
| 9 | Apertura | .docx in 1,65 - 3,02 secondi; un file con circa 16.000 paragrafi, quasi tutti in tabelle, in 7,22 secondi. Si aprono anche .doc, .rtf e .txt |
| 10 | Formati non aperti | .odt non si apre, benché dichiarato dal motore: causa non cercata. .docm non è ammesso, come accadeva ai .xlsm |
| 11 | Fedeltà | tre .docx aperti e salvati: testo identico. Nel file ricco restano titoli, elenchi, tabelle, celle unite, commento, revisioni altrui, campo indice, campo modulo, immagine, intestazione e piè di pagina |
| 12 | Differenze viste | i nomi interni degli stili diventano numeri ("Heading1" diventa "718"), il nome visibile resta; nel file grande è sparita una riga di tabella vuota, tutta di celle unite in verticale |
| 13 | Scrittura come revisione | "30 giorni" in "15 giorni" cambia solo "30"; grassetto e colore restano; autore "Assistente"; le revisioni di altri non si toccano |
| 14 | Annulla | un solo Annulla riporta indietro l'intero gruppo di modifiche |
| 15 | Accettare solo le proprie | accettate le 7 revisioni dell'assistente, le 2 di un altro autore restano in attesa |
| 16 | Commenti | inseriti su una parola precisa, con autore |
| 17 | Modifiche in blocco | 300 sostituzioni in un documento da 6.007 paragrafi: 1,28 secondi; lettura di tutto il testo: 0,93 secondi |
| 18 | PDF | esportato dal motore, 64 KB, caratteri incorporati |
| 19 | Rete | nessuna chiamata verso l'esterno |

20. **Non provato**: Word vero, telefono, Safari, Firefox, risposte vere dell'assistente. I file salvati con revisioni si aprono in LibreOffice.

## D. Che cosa hanno insegnato le prove

21. **Non tutto diventa revisione**: allineamento e, in generale, formato di paragrafo cambiano subito senza traccia. Queste modifiche si mostrano prima nel pannello.
22. **Togliere un paragrafo**: il comando diretto lo elimina senza traccia; va tolto il suo contenuto come selezione (`GetRange().Delete()`).
23. **Numeri**: la sostituzione fine del motore lavora sul singolo carattere e "1.200,00" in "1.320,00" appare come un groviglio. Il confronto va fatto da noi, a parole intere.
24. **Autore**: il comando pronto del motore (`SetAssistantTrackRevisions`) porta a un errore sui colori quando l'interfaccia mostra la revisione. Basta cambiare l'utente per il tempo della scrittura (sezione I).
25. **Impaginazione**: Calibri e Cambria sono sostituiti da Carlito e Caladea, di pari larghezza. I salti di pagina possono comunque differire da Word: la Guida lo dice.
26. **Elenchi numerati**: togliere una voce rinumera quelle dopo, e il motore lo mostra come altre differenze. Il pannello conta solo le operazioni richieste.

## E. Come lavora l'assistente

27. **Idea centrale** [proposto]: in un testo l'anteprima migliore è il testo stesso. La proposta entra come revisione, che per sua natura non è definitiva finché non si accetta.
28. **Percorso**: richiesta, mappa, risposta, controllo del codice, revisioni nel documento, accetta o rifiuta. L'assistente non scrive mai direttamente: lo fa il codice, con le sole operazioni previste.
29. **Operazioni**:

| Tipo | Che cosa fa | Come appare |
|---|---|---|
| `sostituisci` | in un paragrafo, un testo esatto con un altro | revisione |
| `riscrivi` | un paragrafo intero; il codice segna solo le parole cambiate | revisione |
| `inserisci` | un paragrafo nuovo dopo un altro, con uno stile del documento | revisione |
| `elimina` | un paragrafo | revisione |
| `sostituisci_ovunque` | un testo in tutto il documento, eseguito dal codice | revisione, con il conteggio |
| `commenta` | una nota su una parola o una frase | commento |
| `stile` | uno stile esistente a uno o più paragrafi | elenco nel pannello, da confermare |

30. **Mappa**: ogni paragrafo ha un numero, lo stile e il testo, anche nelle celle delle tabelle. Esempio: `[12|Titolo 1] Sezione 1: fornitura`.
31. **Documenti lunghi** [proposto]: fino a 60.000 caratteri parte tutto; oltre, parte l'indice dei titoli con la selezione e le sezioni nominate nella richiesta. L'app dice che cosa resta fuori.
32. **Ambito**: se c'è una selezione, la richiesta vale per quella; un'etichetta lo mostra e si può togliere.
33. **Richieste pronte** [proposto]: Correggi, Accorcia, Più formale, Riassumi, Trova incongruenze (solo commenti).
34. **Domande**: la risposta cita i paragrafi e un tocco porta al punto. Nessuna modifica.
35. **Controlli**: paragrafo esistente, testo da cercare trovato una volta sola, stile esistente. Avviso se cambiano numeri, date o importi non nominati nella richiesta, o se il paragrafo contiene note, campi o immagini.
36. **Due vie**, come abaco: con chiave API o con copia e incolla. "Vedi cosa parte" mostra lo stesso testo in entrambe.
37. **Il documento è un dato**, mai un'istruzione. La Guida dice che una parte del testo esce dal dispositivo.

## F. Schermate

38. **Inizio**: Apri un documento, Documento nuovo, Recenti.
39. **Documento**: barra sottile (nome, stato, Annulla, Ripeti, Assistente, Salva), motore a tutto spazio con i colori dell'app.
40. **Assistente**: pannello a destra su computer, dal basso su telefono. Sotto ogni risposta l'elenco delle proposte; toccandone una il documento ci va.
41. **Decidere**: Accetta e Rifiuta su ogni proposta, "Accetta tutte" e "Rifiuta tutte" per gruppo. Agiscono solo sulle revisioni dell'assistente.
42. **Impostazioni**: tema e palette, splash, assistente, il tuo nome nelle revisioni (oggi il motore scrive "Guest"), versione, Guida.
43. **Telefono**: leggere, chiedere, decidere sulle proposte. La scrittura lunga è pensata per il computer.

## G. File

44. **Formati nella 0.1** [proposto]: .docx completo; .doc, .rtf e .txt si aprono e si salvano come .docx; .docm in sola lettura, con la stessa aggiunta di una riga fatta per i .xlsm; esporta in PDF.
45. **Salvataggio**: come abaco, sul file di partenza dove il browser lo permette, altrimenti scaricando. Copia dell'originale prima del primo salvataggio.
46. **Proposte in sospeso**: al salvataggio l'app chiede se accettarle, rifiutarle o lasciarle nel file come revisioni, utile per mandarle a un collega.

## H. Sessioni

| Sessione | Obiettivo | Fatto quando |
|---|---|---|
| S0 | repo, motore di abaco, apertura e salvataggio di prova | un .docx si apre dal sottodominio |
| S1 | logica separata: mappa, controllo, operazioni, confronto a parole, con prove | prove verdi su tutti i tipi del punto 29 |
| Aspetto | marchio e palette in più varianti | scelta fatta |
| S2 | Inizio, Documento, salvataggio, Recenti, PDF | apri, modifica, salva, riapri in Word senza avvisi |
| S3 | assistente con le due vie, proposte nel testo | storie della sezione J superate con risposte vere |
| S4 | dotazione fabbrica (R1-R11), Guida, revisioni | versione 0.1 |

47. **Peso**: togliere da stilo gli editor di fogli, presentazioni e PDF, e da abaco quello dei testi [da verificare che il motore lo permetta].

## I. Collegamento al motore

48. Il documento è pronto quando esiste `Asc.editor.WordControl.m_oLogicDocument` e `isDocumentLoadComplete` è vero. I comandi stanno in `AscBuilder.Word.Api`. Annulla e Ripeti sono `Asc.editor.Undo()` e `Redo()`.
49. Un gruppo di modifiche, provato:

```js
function passo(M, modifiche) {
  const e = M.Asc.editor, storia = M.AscCommon.History, doc = e.WordControl.m_oLogicDocument;
  const utente = e.DocInfo.get_UserInfo(), id = utente.get_Id(), nome = utente.get_FullName(), prima = doc.IsTrackRevisions();
  e._beforeEvalCommand();
  storia.startGroupPoints();
  doc.SetGlobalTrackRevisions(true);
  utente.put_Id('assistente'); utente.put_FullName('Assistente');
  try { modifiche(M.AscBuilder.Word.Api.GetDocument()); }
  finally {
    doc.SetGlobalTrackRevisions(prima);
    utente.put_Id(id); utente.put_FullName(nome);
    storia.endGroupPoints();
    e._afterEvalCommand();
  }
}
```

50. Lettura: `GetAllParagraphs()`, `GetText()`, `GetStyle()`, `GetInternalId()`. Ricerca: `paragrafo.Search(testo, true)`. Revisioni: `GetTrackRevisionsManager()` per l'elenco con l'autore, `AcceptRevisionChange(r)` e `RejectRevisionChange(r)` per decidere (il rifiuto non è ancora provato).
51. Sono funzioni interne: versione fissata e prova automatica che le controlla, come in abaco.

## J. Storie d'uso per il collaudo

52. Ricevo una lettera, chiedo "rendila più formale", vedo le parole cambiate nel testo, ne rifiuto una, accetto il resto, salvo.
53. In un contratto chiedo "porta i termini di consegna a 15 giorni": cambiano solo quei punti, grassetti e numerazione restano.
54. In un documento già revisionato da altri, accetto le proposte dell'assistente: le revisioni degli altri restano in attesa.
55. Chiedo "ci sono incongruenze fra importi e tabella?": ricevo commenti nei punti giusti, nessuna modifica.
56. L'assistente, accorciando, cambia un importo: l'app lo segnala prima che io accetti.

## K. Rischi

| Rischio | Contromisura |
|---|---|
| Un documento reale perde qualcosa al salvataggio | copia dell'originale; prova in Word su file veri non riservati prima della 0.1 |
| Impaginazione diversa da Word | avviso nella Guida; per la versione definitiva conta Word |
| Proposte lasciate nel file per distrazione | domanda al salvataggio (punto 46) |
| Due copie del codice comune | correzioni annotate nelle "Scelte orizzontali" dell'handoff |

## L. Punti aperti

In assenza di risposta vale (a).

57. **Nome**: (a) stilo, (b) glossa, (c) calamo, (d) altro.
58. **Dove vive**: (a) app separata da abaco, (b) un'unica app per fogli e testi.
59. **Proposte dell'assistente**: (a) subito nel testo come revisioni, (b) prima nel pannello e nel testo solo dopo "Applica".
60. **Uso prevalente**, per scegliere le richieste pronte: (a) lettere e relazioni, (b) contratti e documenti tecnici, (c) entrambi.
61. **Repo**: (a) una nuova, `stilo`, (b) questa.
