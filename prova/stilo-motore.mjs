// Prove dell'editor di testi nel motore di abaco. Da copiare in prova/ di abaco, dopo "npm run motore".
// Uso: python3 prova/genera-documento.py /tmp/doc && DOC=/tmp/doc node prova/stilo-motore.mjs   (CHROMIUM=... per un browser diverso da Chrome)
import fs from 'node:fs';
import { chiudi, esito, esterne, pagina, sito } from './sito.mjs';

const byte = (f) => [...fs.readFileSync(f)], FOGLIO = byte('prova/file/prova-1-ricco.xlsx'), TESTO = byte(`${process.env.DOC}/ricco.docx`), LUNGO = byte(`${process.env.DOC}/lungo.docx`);
await pagina.goto(`${sito}/vuota`);
await pagina.waitForFunction(() => document.getElementById('stato').textContent === 'Motore pronto', null, { timeout: 60000 });

await pagina.evaluate(() => {
  let quanti = 0;
  const cornici = window.cornici = { a: document.getElementById('cornice') };
  window.chiedi = (c, type, payload) => new Promise((ok, no) => {
    const id = `prova-${++quanti}`, scadenza = setTimeout(() => no(new Error('il motore non risponde')), 40000);
    addEventListener('message', function ascolta(e) {
      if (e.data?.id !== id || e.source !== cornici[c].contentWindow) return;
      removeEventListener('message', ascolta); clearTimeout(scadenza);
      if (e.data.type === 'document:error') no(new Error(e.data.payload.message)); else ok(e.data.payload);
    });
    cornici[c].contentWindow.postMessage({ id, type, payload }, location.origin);
  });
  // Il file pronto: w finestra interna, e editor, d modello (documento o cartella di fogli)
  const trova = window.trova = (w) => {
    try { const e = w.Asc?.editor; if (e?.isDocumentLoadComplete) { const d = e.WordControl?.m_oLogicDocument ?? e.wbModel; if (d) return { w, e, d, tipo: e.wbModel ? 'foglio' : 'testo' }; } } catch { return null; }
    for (let i = 0; i < w.frames.length; i++) { const m = trova(w.frames[i]); if (m) return m; }
    return null;
  };
  window.apri = async (c, nome, b) => {
    const prima = trova(cornici[c].contentWindow)?.d;
    await chiedi(c, 'document:open-file', { file: new File([new Uint8Array(b)], nome) });
    for (let i = 0; i < 300; i++) { const m = trova(cornici[c].contentWindow); if (m && m.d !== prima) return m.tipo; await new Promise((ok) => setTimeout(ok, 50)); }
    return 'mai pronto';
  };
  window.seconda = () => new Promise((ok) => {
    const f = cornici.b = document.createElement('iframe');
    f.src = '/cornice.html?embed=1&locale=it';
    addEventListener('message', function pronta(e) { if (e.source === f.contentWindow && e.data?.type === 'document:ready') { removeEventListener('message', pronta); ok(); } });
    document.body.append(f);
  });
  // Un gruppo di modifiche, un solo Annulla. Con rev le modifiche entrano come revisioni firmate "Assistente".
  // Il gruppo si chiude in modo asincrono: due gruppi attaccati lasciano il motore "occupato" per sempre, e il salvataggio non risponde più.
  // Per questo si mettono in coda: ognuno aspetta che il precedente sia finito.
  let coda = Promise.resolve();
  window.passo = (m, fai, rev) => coda = coda.then(() => new Promise((ok, no) => {
    const { e, d } = m, storia = m.w.AscCommon.History, u = e.DocInfo.get_UserInfo(), id = u.get_Id(), nome = u.get_FullName(), prima = d.IsTrackRevisions();
    e._beforeEvalCommand(); storia.startGroupPoints();
    if (rev) { d.SetGlobalTrackRevisions(true); u.put_Id('assistente'); u.put_FullName('Assistente'); }
    let errore;
    try { fai(m.w.AscBuilder.Word.Api.GetDocument(), m.w.AscBuilder.Word.Api); } catch (x) { errore = x; } finally { if (rev) { d.SetGlobalTrackRevisions(prima); u.put_Id(id); u.put_FullName(nome); } storia.endGroupPoints(); }
    e._afterEvalCommand(() => {
      const libero = () => e.isLongAction() ? setTimeout(libero, 20) : errore ? no(errore) : ok();
      libero();
    });
  }));
  window.revisioni = (m) => {
    const g = m.d.GetTrackRevisionsManager(); g.CompleteTrackChanges();
    const t = g.Get_AllChanges();
    return (t instanceof Map ? [...t.values()] : Object.values(t)).flat();
  };
  // Dopo ogni decisione l'elenco si rilegge: una può chiuderne altre.
  window.decidi = (m, come) => { let n = 0; for (let r; n < 999 && (r = revisioni(m).find((x) => x.get_UserName() === 'Assistente')); n++) m.d[come](r); return n; };
  window.paragrafi = (m) => m.w.AscBuilder.Word.Api.GetDocument().GetAllParagraphs();
  window.proponi = (m) => passo(m, (d, api) => {
    const P = d.GetAllParagraphs();
    P[5].Search('30 giorni', true)[0].Select(); api.ReplaceTextSmart(['15 giorni']);
    P[9].GetRange().Delete();   // non P[9].Delete(): toglierebbe il paragrafo senza lasciare la revisione
  }, true);
});
const apri = (c, nome, b) => pagina.evaluate((x) => apri(...x), [c, nome, b]);

esito(await apri('a', 'f.xlsx', FOGLIO) === 'foglio', 'si apre un foglio');
await pagina.evaluate(() => seconda());
esito(await apri('b', 'd.docx', TESTO) === 'testo', 'si apre un documento nella seconda cornice, con il foglio ancora aperto');

const r = await pagina.evaluate(async () => {
  const A = trova(cornici.a.contentWindow), B = trova(cornici.b.contentWindow), altri = () => revisioni(B).map((x) => x.get_UserName()), riga = (i) => paragrafi(B)[i].GetText();
  const o = { prima: riga(5), nona: riga(9) };
  await proponi(B); o.proposta = riga(5); o.autori = altri();
  o.rifiutate = decidi(B, 'RejectRevisionChange'); o.dopoRifiuto = [riga(5), riga(9), altri()];
  await proponi(B); B.e.Undo(); o.dopoAnnulla = [riga(5), riga(9), altri()];
  await proponi(B); decidi(B, 'AcceptRevisionChange'); o.dopoAccetta = [riga(5), altri()];
  // dettato: testo al cursore, un Annulla per frase
  const n = paragrafi(B).length, base = riga(5);
  paragrafi(B)[5].Search('penale.', true)[0].Select(); B.d.MoveCursorRight(false, false);
  passo(B, (d) => d.EnterText(' Prima frase.'));   // senza aspettare: la seconda si mette in coda
  await passo(B, (d) => { d.EnterText(' Seconda.'); d.InsertParagraphBreak(); d.EnterText('Nuovo capoverso.'); });
  o.dettato = [riga(5).trim().endsWith('Prima frase. Seconda.'), riga(6).trim(), paragrafi(B).length - n];
  B.e.Undo(); o.unaFrase = riga(5).trim().endsWith('penale. Prima frase.'); B.e.Undo(); o.tutto = riga(5) === base;
  // il foglio accanto si scrive e si salva senza disturbare il documento
  const c = A.w.AscBuilder.Cell.Api.GetActiveSheet().GetRange('A1');
  A.e._beforeEvalCommand(); c.SetValue('prova'); A.e._afterEvalCommand();
  o.cella = c.GetValue();
  o.salvati = [(await chiedi('a', 'document:save', { targetExt: 'XLSX' })).file.size, (await chiedi('b', 'document:save', { targetExt: 'DOCX' })).file.size, (await chiedi('b', 'document:save', { targetExt: 'PDF' })).file.size];
  return o;
});
const altrui = (x) => x.length === 2 && x.every((n) => n === 'Mario Rossi'), uguali = ([a, b, c]) => a === r.prima && b === r.nona && altrui(c);
esito(r.proposta.includes('3015 giorni') && r.autori.includes('Assistente'), 'la proposta entra come revisione e cambia solo il numero');
esito(r.rifiutate > 0 && uguali(r.dopoRifiuto), 'rifiutare riporta il testo com\'era e lascia le revisioni di altri');
esito(uguali(r.dopoAnnulla), 'un solo Annulla toglie tutto il gruppo');
esito(r.dopoAccetta[0].includes('entro 15 giorni') && altrui(r.dopoAccetta[1]), 'accettare rende definitive solo le proposte dell\'assistente');
esito(r.dettato[0] && r.dettato[1] === 'Nuovo capoverso.' && r.dettato[2] === 1, 'il dettato entra al cursore, con il capoverso');
esito(r.unaFrase && r.tutto, 'un Annulla per ogni frase dettata');
esito(r.cella === 'prova' && r.salvati.every((n) => n > 1000), `foglio e documento si salvano insieme, e il documento anche in PDF (${r.salvati.join(', ')} byte)`);

await apri('b', 'l.docx', LUNGO);
const t = await pagina.evaluate(async () => {
  const B = trova(cornici.b.contentWindow), da = performance.now();
  await passo(B, (d, api) => { for (const p of d.GetAllParagraphs()) if (p.GetText().startsWith('Il fornitore')) { p.Search('30 giorni', true)[0].Select(); api.ReplaceTextSmart(['15 giorni']); } }, true);
  return [Math.round(performance.now() - da), revisioni(B).filter((x) => x.get_UserName() === 'Assistente').length];
});
esito(t[1] === 600, `300 sostituzioni in blocco in ${t[0]} ms`);
esito(!esterne.size, 'nessuna chiamata verso l\'esterno');
await chiudi();
