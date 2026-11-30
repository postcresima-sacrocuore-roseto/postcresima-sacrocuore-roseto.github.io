/** @OnlyCurrentDoc */

/**
 * PANETTONI POST CRESIMA 2026
 * Backend su Google Sheet per la pagina dei padrini.
 *
 * Primo avvio: esegui una volta la funzione "setup" dall'editor.
 * Crea i fogli Vendite, Scorte, Padrini e Config se non esistono
 * (quelli già presenti non vengono toccati).
 *
 * Se le formule dei fogli Scorte o Padrini danno #ERROR!,
 * esegui la funzione "riparaFormule".
 */

const GUSTI = [
  { id: 'mandorlato', nome: 'Mandorlato',        iniziali: 36 },
  { id: 'bosco',      nome: 'Frutti di bosco',   iniziali: 48 },
  { id: 'cioccolati', nome: '3 cioccolati',      iniziali: 68 },
  { id: 'pera',       nome: 'Pera e cioccolato', iniziali: 48 },
];

const PADRINI = [
  'Matteo e Debora',
  'Italo e Sara',
  'Andrea e Maria',
  'Andrea e Beatrice',
  'Alex ed Elisa',
  'Alfonso e Laura',
  'Simone e Chiara',
  'Vincenzo e Melania',
  'Antonio e Sara',
];

// Vecchi nomi (versione 1) da convertire con la funzione rinominaPadrini
const NOMI_VECCHI = {
  'Debora e Matteo': 'Matteo e Debora',
  'Beatrice e Andrea': 'Andrea e Beatrice',
  'Laura e Alfonso': 'Alfonso e Laura',
  'Melania e Vincenzo': 'Vincenzo e Melania',
};

const PREZZO_DEFAULT = 20;
const PIN_DEFAULT = 'CAMBIAMI';

// Colonne del foglio Vendite (1 = A)
const COL = { ID: 1, DATA: 2, PADRINO: 3, GUSTO1: 4, PEZZI: 8, IMPORTO: 9, NOTE: 10, STATO: 11, ANNULLATA_IL: 12, CONSEGNATA_IL: 13, PRELEVATA_IL: 14 };

/* ---------------------------------------------------------------- */
/* SETUP                                                            */
/* ---------------------------------------------------------------- */

function setup() {
  const ss = SpreadsheetApp.getActive();

  // Config
  let cfg = ss.getSheetByName('Config');
  if (!cfg) {
    cfg = ss.insertSheet('Config');
    cfg.getRange('A1:B3').setValues([
      ['PIN padrini', PIN_DEFAULT],
      ['Prezzo per panettone (€)', PREZZO_DEFAULT],
      ['Vendite aperte (SI/NO)', 'SI'],
    ]);
    cfg.getRange('A1:A3').setFontWeight('bold');
    cfg.setColumnWidth(1, 220);
  }

  // Vendite
  let v = ss.getSheetByName('Vendite');
  if (!v) {
    v = ss.insertSheet('Vendite');
    const head = ['ID', 'Data e ora', 'Padrino']
      .concat(GUSTI.map(g => g.nome))
      .concat(['Pezzi', 'Importo €', 'Cliente', 'Stato', 'Annullata il', 'Consegnata il', 'Prelevata il']);
    v.getRange(1, 1, 1, head.length).setValues([head])
      .setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
    v.setFrozenRows(1);
    v.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
    v.getRange('I:I').setNumberFormat('€ #,##0');
    v.getRange('L:N').setNumberFormat('dd/MM/yyyy HH:mm');
    v.setColumnWidth(10, 220);
  }

  // Scorte
  let s = ss.getSheetByName('Scorte');
  if (!s) {
    s = ss.insertSheet('Scorte');
    s.getRange('A1:D1').setValues([['Gusto', 'Iniziali', 'Venduti', 'Rimasti']])
      .setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
    GUSTI.forEach((g, i) => {
      const r = i + 2;
      const colLetter = String.fromCharCode(64 + COL.GUSTO1 + i); // D, E, F, G
      s.getRange(r, 1, 1, 2).setValues([[g.nome, g.iniziali]]);
    });
    const t = GUSTI.length + 2;
    s.getRange(t, 1).setValue('TOTALE');
    s.getRange(t, 1, 1, 4).setFontWeight('bold');
    s.setColumnWidth(1, 180);
  }

  // Padrini
  let p = ss.getSheetByName('Padrini');
  if (!p) {
    p = ss.insertSheet('Padrini');
    p.getRange('A1:F1').setValues([['Padrino', 'Pezzi venduti', 'Da versare €', 'Bonifico fatto', 'Data bonifico', 'Note']])
      .setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
    PADRINI.forEach((nome, i) => {
      const r = i + 2;
      p.getRange(r, 1).setValue(nome);
    });
    const last = PADRINI.length + 1;
    p.getRange(2, 4, PADRINI.length, 1).insertCheckboxes();
    p.getRange(2, 3, PADRINI.length, 1).setNumberFormat('€ #,##0');
    p.getRange(2, 5, PADRINI.length, 1).setNumberFormat('dd/MM/yyyy');
    const t = last + 1;
    p.getRange(t, 1).setValue('TOTALE');
    p.getRange(t, 3).setNumberFormat('€ #,##0');
    p.getRange(t, 4).setNumberFormat('"versati " € #,##0');
    p.getRange(t, 1, 1, 4).setFontWeight('bold');
    p.setColumnWidth(1, 180);
  }

  riparaFormule();
  aggiornaReport_();

  // Elimina il "Foglio1" vuoto creato di default, se c'è ed è vuoto
  const def = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

/**
 * Scrive (o riscrive) le formule dei fogli Scorte e Padrini,
 * usando il separatore giusto per la lingua del foglio (; in italiano).
 */
function riparaFormule() {
  const ss = SpreadsheetApp.getActive();
  const sep = separatore_();
  const f = txt => txt.replace(/,/g, sep);

  const s = ss.getSheetByName('Scorte');
  GUSTI.forEach((g, i) => {
    const r = i + 2;
    const c = String.fromCharCode(64 + COL.GUSTO1 + i); // D, E, F, G
    s.getRange(r, 3).setFormula(f(`=SUMIFS(Vendite!${c}:${c},Vendite!K:K,"<>annullata")`));
    s.getRange(r, 4).setFormula(`=B${r}-C${r}`);
  });
  const ts = GUSTI.length + 2;
  ['B', 'C', 'D'].forEach((c, k) => s.getRange(ts, 2 + k).setFormula(`=SUM(${c}2:${c}${ts - 1})`));

  const p = ss.getSheetByName('Padrini');
  const last = PADRINI.length + 1;
  PADRINI.forEach((nome, i) => {
    const r = i + 2;
    p.getRange(r, 2).setFormula(f(`=SUMIFS(Vendite!H:H,Vendite!C:C,A${r},Vendite!K:K,"<>annullata")`));
    p.getRange(r, 3).setFormula(`=B${r}*Config!$B$2`);
  });
  const tp = last + 1;
  p.getRange(tp, 2).setFormula(`=SUM(B2:B${last})`);
  p.getRange(tp, 3).setFormula(`=SUM(C2:C${last})`);
  p.getRange(tp, 4).setFormula(f(`=SUMIF(D2:D${last},1=1,C2:C${last})`));
}

/**
 * Aggiorna i nomi dei padrini nei fogli Padrini e Vendite
 * (vecchio ordine "lei e lui" -> nuovo ordine "lui e lei").
 * Si può eseguire più volte senza problemi.
 */
function rinominaPadrini() {
  const ss = SpreadsheetApp.getActive();
  const p = ss.getSheetByName('Padrini');
  p.getRange(2, 1, PADRINI.length, 1).setValues(PADRINI.map(n => [n]));

  const v = ss.getSheetByName('Vendite');
  const n = v.getLastRow() - 1;
  if (n > 0) {
    const r = v.getRange(2, COL.PADRINO, n, 1);
    r.setValues(r.getValues().map(x => [NOMI_VECCHI[x[0]] || x[0]]));
  }
}

/** Prova una formula con la virgola: se dà errore, il foglio vuole il punto e virgola. */
function separatore_() {
  const cell = SpreadsheetApp.getActive().getSheetByName('Config').getRange('Z1');
  cell.setFormula('=SUM(1,2)');
  SpreadsheetApp.flush();
  const ok = cell.getValue() === 3;
  cell.clearContent();
  return ok ? ',' : ';';
}

/* ---------------------------------------------------------------- */
/* API                                                              */
/* ---------------------------------------------------------------- */

function doGet(e) {
  try {
    // Lettura pubblica per la pagina /natale: solo numeri, nessun nome, nessun PIN
    if (e && e.parameter && e.parameter.pubblico) return json_({ ok: true, pubblico: pubblico_() });
    const pin = (e && e.parameter && e.parameter.pin) || '';
    checkPin_(pin);
    return json_({ ok: true, stato: stato_() });
  } catch (err) {
    return json_({ ok: false, errore: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    checkPin_(body.pin);
    lock.waitLock(15000);

    if (body.azione === 'vendi') vendi_(body);
    else if (body.azione === 'annulla') annulla_(body);
    else if (body.azione === 'consegna') consegna_(body);
    else if (body.azione === 'preleva') preleva_(body);
    else if (body.azione === 'segna') segna_(body);
    else throw new Error('Azione non valida');

    SpreadsheetApp.flush();
    // Il report NON si aggiorna qui (rallentava ogni conferma): lo fa un timer ogni 15 minuti
    // (funzione attivaReportAutomatico) oppure il menu Panettoni > Aggiorna report.
    return json_({ ok: true, stato: stato_() });
  } catch (err) {
    return json_({ ok: false, errore: err.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------------------------------------------------------------- */

function vendi_(b) {
  const cfg = config_();
  if (String(cfg.aperte).toUpperCase() !== 'SI') throw new Error('Le vendite sono chiuse');
  if (PADRINI.indexOf(b.padrino) < 0) throw new Error('Padrino non riconosciuto');

  const q = GUSTI.map(g => Math.max(0, parseInt((b.quantita || {})[g.id], 10) || 0));
  const pezzi = q.reduce((a, n) => a + n, 0);
  if (pezzi === 0) throw new Error('Nessun panettone selezionato');
  if (pezzi > 50) throw new Error('Quantità troppo alta, controlla');

  const st = { scorte: rimastiVeloce_() };
  GUSTI.forEach((g, i) => {
    const rim = st.scorte[i].rimasti;
    if (q[i] > rim) {
      throw new Error(rim === 0
        ? `${g.nome} è esaurito`
        : `${g.nome}: ne restano solo ${rim}`);
    }
  });

  const note = String(b.cliente || b.note || '').trim().slice(0, 100);
  if (!note) throw new Error('Scrivi per chi è il panettone');
  const id = Utilities.getUuid().slice(0, 8);
  const row = [id, new Date(), b.padrino].concat(q).concat([pezzi, pezzi * cfg.prezzo, note, '']);
  SpreadsheetApp.getActive().getSheetByName('Vendite').appendRow(row);
}

function annulla_(b) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  if (n < 1) throw new Error('Vendita non trovata');
  const ids = sh.getRange(2, COL.ID, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (String(ids[i][0]) === String(b.id)) {
      const r = i + 2;
      const padrino = sh.getRange(r, COL.PADRINO).getValue();
      if (padrino !== b.padrino) throw new Error('Puoi eliminare solo le tue prenotazioni');
      if (sh.getRange(r, COL.CONSEGNATA_IL).getValue()) throw new Error('È già consegnata: prima togli la consegna');
      intestazioniExtra_(sh);
      sh.getRange(r, COL.STATO).setValue('annullata');
      sh.getRange(r, COL.ANNULLATA_IL).setValue(new Date()).setNumberFormat('dd/MM/yyyy HH:mm');
      sh.getRange(r, 1, 1, COL.STATO).setFontColor('#999999').setFontLine('line-through');
      return;
    }
  }
  throw new Error('Vendita non trovata');
}

function consegna_(b) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  if (n < 1) throw new Error('Prenotazione non trovata');
  const ids = sh.getRange(2, COL.ID, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (String(ids[i][0]) === String(b.id)) {
      const r = i + 2;
      if (sh.getRange(r, COL.PADRINO).getValue() !== b.padrino) throw new Error('Puoi gestire solo le tue prenotazioni');
      if (String(sh.getRange(r, COL.STATO).getValue()) === 'annullata') throw new Error('Questa prenotazione è stata eliminata');
      intestazioniExtra_(sh);
      const riga = sh.getRange(r, 1, 1, COL.CONSEGNATA_IL);
      if (b.togli) {
        sh.getRange(r, COL.CONSEGNATA_IL).clearContent();
        riga.setBackground(null);
      } else {
        sh.getRange(r, COL.CONSEGNATA_IL).setValue(new Date()).setNumberFormat('dd/MM/yyyy HH:mm');
        // consegnata implica prelevata
        if (!sh.getRange(r, COL.PRELEVATA_IL).getValue()) sh.getRange(r, COL.PRELEVATA_IL).setValue(new Date()).setNumberFormat('dd/MM/yyyy HH:mm');
        riga.setBackground('#e3f2e7');
      }
      return;
    }
  }
  throw new Error('Prenotazione non trovata');
}

/** Intestazioni delle colonne aggiunte dopo la prima versione. */
function intestazioniExtra_(sh) {
  [[COL.ANNULLATA_IL, 'Annullata il'], [COL.CONSEGNATA_IL, 'Consegnata il'], [COL.PRELEVATA_IL, 'Prelevata il']].forEach(([c, t]) => {
    const h = sh.getRange(1, c);
    if (!h.getValue()) h.setValue(t).setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
  });
}

/* ---------------------------------------------------------------- */
/* REPORT (solo nel foglio, non visibile ai padrini)                */
/* ---------------------------------------------------------------- */

/** Menu "Panettoni" nel foglio. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Panettoni')
    .addItem('Aggiorna report', 'aggiornaReport')
    .addToUi();
}

function aggiornaReport() { aggiornaReport_(); }

function aggiornaReport_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const giorno = d => (d instanceof Date) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  const g = {};
  const conta = (k, campo, x) => {
    if (!k) return;
    if (!g[k]) g[k] = { prenotati: 0, disdetti: 0, consegnati: 0 };
    g[k][campo] += x;
  };

  const v = ss.getSheetByName('Vendite');
  const n = v.getLastRow() - 1;
  let totP = 0, totD = 0, totC = 0;
  if (n > 0) {
    v.getRange(2, 1, n, COL.CONSEGNATA_IL).getValues().forEach(r => {
      const pz = Number(r[COL.PEZZI - 1]) || 0;
      const ann = String(r[COL.STATO - 1]) === 'annullata';
      conta(giorno(r[COL.DATA - 1]), 'prenotati', pz); totP += pz;
      if (ann) { conta(giorno(r[COL.ANNULLATA_IL - 1] || r[COL.DATA - 1]), 'disdetti', pz); totD += pz; }
      if (!ann && r[COL.CONSEGNATA_IL - 1] instanceof Date) { conta(giorno(r[COL.CONSEGNATA_IL - 1]), 'consegnati', pz); totC += pz; }
    });
  }
  const iniziali = ss.getSheetByName('Scorte').getRange(2, 2, GUSTI.length, 1).getValues()
    .reduce((a, x) => a + (Number(x[0]) || 0), 0);
  const netti = totP - totD;

  let rep = ss.getSheetByName('Report');
  if (!rep) rep = ss.insertSheet('Report');
  rep.clear();
  rep.getRange('A1').setValue('Report prenotazioni panettoni').setFontWeight('bold').setFontSize(14).setFontColor('#8B1E2D');
  rep.getRange('A2').setValue('Aggiornato il ' + Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm')).setFontColor('#8a7d7f');

  rep.getRange('A4:B9').setValues([
    ['Prenotati (netti)', netti],
    ['Disdetti', totD],
    ['Consegnati', totC],
    ['Da consegnare', netti - totC],
    ['Rimasti', iniziali - netti],
    ['Totale da raccogliere €', netti * config_().prezzo],
  ]);
  rep.getRange('A4:A9').setFontWeight('bold');
  rep.getRange('B9').setNumberFormat('€ #,##0');

  const head = ['Giorno', 'Prenotati', 'Disdetti', 'Netto del giorno', 'Totale progressivo', 'Consegnati'];
  rep.getRange(11, 1, 1, head.length).setValues([head])
    .setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
  let cum = 0;
  const righe = Object.keys(g).sort().map(k => {
    const x = g[k]; const net = x.prenotati - x.disdetti; cum += net;
    const [yy, mm, dd] = k.split('-');
    return [dd + '/' + mm + '/' + yy, x.prenotati, x.disdetti, net, cum, x.consegnati];
  });
  if (righe.length) rep.getRange(12, 1, righe.length, head.length).setValues(righe);
  rep.setColumnWidth(1, 190);
  rep.setFrozenRows(0);
}

/** Segna come prelevate (ritirate) più prenotazioni della stessa coppia. */
function preleva_(b) {
  const ids = (b.ids || []).map(String);
  if (!ids.length) throw new Error('Niente da prelevare');
  const sh = SpreadsheetApp.getActive().getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  if (n < 1) throw new Error('Prenotazioni non trovate');
  intestazioniExtra_(sh);
  const dati = sh.getRange(2, 1, n, COL.PRELEVATA_IL).getValues();
  const ora = new Date();
  let fatti = 0;
  dati.forEach((r, i) => {
    if (ids.indexOf(String(r[COL.ID - 1])) < 0) return;
    if (r[COL.PADRINO - 1] !== b.padrino) return;
    if (String(r[COL.STATO - 1]) === 'annullata') return;
    if (b.togli) {
      if (!r[COL.PRELEVATA_IL - 1] || r[COL.CONSEGNATA_IL - 1]) return;
      sh.getRange(i + 2, COL.PRELEVATA_IL).clearContent();
    } else {
      if (r[COL.PRELEVATA_IL - 1]) return;
      sh.getRange(i + 2, COL.PRELEVATA_IL).setValue(ora).setNumberFormat('dd/MM/yyyy HH:mm');
    }
    fatti++;
  });
  if (!fatti) throw new Error(b.togli ? 'Niente da annullare' : 'Niente da prelevare');
}

/** Dati pubblici: solo scorte e totali. */
function pubblico_() {
  const st = stato_();
  const prenotati = st.scorte.reduce((a, x) => a + x.venduti, 0);
  const totale = st.scorte.reduce((a, x) => a + x.iniziali, 0);
  return {
    prenotati: prenotati,
    totale: totale,
    rimasti: totale - prenotati,
    scorte: st.scorte.map(x => ({ id: x.id, nome: x.nome, iniziali: x.iniziali, rimasti: Math.max(0, x.rimasti) })),
  };
}

/* ---------------------------------------------------------------- */
/* ESTENSIONI GENERICHE (per non dover ritoccare lo script)          */
/* ---------------------------------------------------------------- */

/** Colonne gestite dallo script: non modificabili con "segna". */
const CAMPI_PROTETTI = ['ID', 'Data e ora', 'Padrino', 'Pezzi', 'Importo €', 'Cliente', 'Stato',
  'Annullata il', 'Consegnata il', 'Prelevata il'].concat(GUSTI.map(g => g.nome));

/** Colonne aggiunte dopo la N (dalla O in poi), restituite alla pagina così come sono. */
function campiExtra_(head, r) {
  const o = {};
  for (let c = COL.PRELEVATA_IL; c < head.length; c++) {
    const h = head[c]; if (!h) continue;
    const v = r[c];
    o[h] = v instanceof Date ? v.toISOString() : v;
  }
  return o;
}

/**
 * Azione generica: scrive (o cancella) un valore in una colonna "extra" del foglio Vendite,
 * solo sulle prenotazioni della propria coppia. Se la colonna non esiste viene creata.
 * body: { ids: [...], campo: 'Nome colonna', valore?: testo, togli?: true }
 * Senza valore scrive data e ora attuali.
 */
function segna_(b) {
  const campo = String(b.campo || '').trim();
  if (!/^[\wÀ-ÿ' .-]{2,30}$/.test(campo)) throw new Error('Campo non valido');
  if (CAMPI_PROTETTI.indexOf(campo) >= 0) throw new Error('Campo non modificabile');
  const ids = (b.ids || (b.id ? [b.id] : [])).map(String);
  if (!ids.length) throw new Error('Nessuna prenotazione indicata');

  const sh = SpreadsheetApp.getActive().getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  if (n < 1) throw new Error('Prenotazioni non trovate');
  const nc = Math.max(COL.PRELEVATA_IL, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, nc).getValues()[0].map(String);
  let c = head.indexOf(campo) + 1;
  if (!c) {
    c = nc + 1;
    sh.getRange(1, c).setValue(campo).setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
  }
  const dati = sh.getRange(2, 1, n, COL.STATO).getValues();
  let fatti = 0;
  dati.forEach((r, i) => {
    if (ids.indexOf(String(r[COL.ID - 1])) < 0 || r[COL.PADRINO - 1] !== b.padrino) return;
    if (String(r[COL.STATO - 1]) === 'annullata') return;
    const cell = sh.getRange(i + 2, c);
    if (b.togli) cell.clearContent();
    else if (b.valore !== undefined && b.valore !== null) cell.setValue(String(b.valore).slice(0, 200));
    else cell.setValue(new Date()).setNumberFormat('dd/MM/yyyy HH:mm');
    fatti++;
  });
  if (!fatti) throw new Error('Niente da aggiornare');
}

/** Impostazioni libere dal foglio Config, dalla riga 4 in giù (colonna A = nome, B = valore). */
function impostazioni_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Config');
  const n = sh.getLastRow() - 3;
  const o = {};
  if (n > 0) sh.getRange(4, 1, n, 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return o;
}

/** Rimasti per gusto con una sola lettura (usato per controllare le scorte prima di vendere). */
function rimastiVeloce_() {
  const ss = SpreadsheetApp.getActive();
  const iniz = ss.getSheetByName('Scorte').getRange(2, 2, GUSTI.length, 1).getValues();
  const sh = ss.getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  const vend = GUSTI.map(() => 0);
  if (n > 0) {
    sh.getRange(2, COL.GUSTO1, n, COL.STATO - COL.GUSTO1 + 1).getValues().forEach(r => {
      if (String(r[r.length - 1]) === 'annullata') return;
      GUSTI.forEach((g, i) => vend[i] += Number(r[i]) || 0);
    });
  }
  return GUSTI.map((g, i) => ({ id: g.id, nome: g.nome, rimasti: (Number(iniz[i][0]) || 0) - vend[i] }));
}

/**
 * Da eseguire UNA volta dall'editor: aggiorna la scheda Report da sola ogni 15 minuti.
 * Si può rieseguire senza creare doppioni.
 */
function attivaReportAutomatico() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'aggiornaReport')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('aggiornaReport').timeBased().everyMinutes(15).create();
  aggiornaReport_();
}

function stato_() {
  const ss = SpreadsheetApp.getActive();
  const cfg = config_();

  // Scorte iniziali dal foglio Scorte (modificabili a mano)
  const sc = ss.getSheetByName('Scorte').getRange(2, 1, GUSTI.length, 2).getValues();
  const venduti = GUSTI.map(() => 0);
  const perPadrino = {};
  PADRINI.forEach(p => perPadrino[p] = 0);
  const vendite = [];

  const tz = ss.getSpreadsheetTimeZone();
  const giorno = d => (d instanceof Date) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  const perGiorno = {};
  const conta = (g, campo, x) => {
    if (!g) return;
    if (!perGiorno[g]) perGiorno[g] = { giorno: g, prenotati: 0, disdetti: 0 };
    perGiorno[g][campo] += x;
  };

  const sh = ss.getSheetByName('Vendite');
  const n = sh.getLastRow() - 1;
  if (n > 0) {
    const nc = Math.max(COL.PRELEVATA_IL, sh.getLastColumn());
    const head = sh.getRange(1, 1, 1, nc).getValues()[0].map(String);
    const rows = sh.getRange(2, 1, n, nc).getValues();
    rows.forEach(r => {
      const annullata = String(r[COL.STATO - 1]) === 'annullata';
      const pzRiga = GUSTI.reduce((a, g, i) => a + (Number(r[COL.GUSTO1 - 1 + i]) || 0), 0);
      conta(giorno(r[COL.DATA - 1]), 'prenotati', pzRiga);
      if (annullata) conta(giorno(r[COL.ANNULLATA_IL - 1] || r[COL.DATA - 1]), 'disdetti', pzRiga);
      const q = GUSTI.map((g, i) => Number(r[COL.GUSTO1 - 1 + i]) || 0);
      if (!annullata) {
        q.forEach((x, i) => venduti[i] += x);
        const pz = q.reduce((a, x) => a + x, 0);
        if (perPadrino[r[2]] === undefined) perPadrino[r[2]] = 0;
        perPadrino[r[2]] += pz;
      }
      vendite.push({
        id: String(r[0]),
        data: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
        padrino: r[2],
        quantita: q,
        note: r[COL.NOTE - 1],
        annullata: annullata,
        consegnata: r[COL.CONSEGNATA_IL - 1] instanceof Date,
        consegnataIl: r[COL.CONSEGNATA_IL - 1] instanceof Date ? r[COL.CONSEGNATA_IL - 1].toISOString() : '',
        prelevata: r[COL.PRELEVATA_IL - 1] instanceof Date,
        campi: campiExtra_(head, r),
      });
    });
  }

  // Bonifici dal foglio Padrini
  const bon = {};
  const ps = ss.getSheetByName('Padrini');
  ps.getRange(2, 1, PADRINI.length, 4).getValues().forEach(r => bon[r[0]] = r[3] === true);

  return {
    prezzo: cfg.prezzo,
    aperte: String(cfg.aperte).toUpperCase() === 'SI',
    gusti: GUSTI.map(g => ({ id: g.id, nome: g.nome })),
    scorte: GUSTI.map((g, i) => {
      const iniz = Number(sc[i][1]) || 0;
      return { id: g.id, nome: g.nome, iniziali: iniz, venduti: venduti[i], rimasti: iniz - venduti[i] };
    }),
    padrini: PADRINI.map(p => ({ nome: p, pezzi: perPadrino[p] || 0, bonifico: !!bon[p] })),
    vendite: vendite.slice(-400).reverse(),
    impostazioni: impostazioni_(),
    aggiornato: new Date().toISOString(),
  };
}

let CFG_CACHE_ = null;
function config_() {
  if (CFG_CACHE_) return CFG_CACHE_;
  const v = SpreadsheetApp.getActive().getSheetByName('Config').getRange('B1:B3').getValues();
  CFG_CACHE_ = { pin: String(v[0][0]), prezzo: Number(v[1][0]) || PREZZO_DEFAULT, aperte: v[2][0] };
  return CFG_CACHE_;
}

function checkPin_(pin) {
  const cfg = config_();
  if (cfg.pin === PIN_DEFAULT) throw new Error('PIN non ancora impostato nel foglio Config');
  if (String(pin || '').trim() !== cfg.pin.trim()) throw new Error('PIN errato');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
