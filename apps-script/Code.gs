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
const COL = { ID: 1, DATA: 2, PADRINO: 3, GUSTO1: 4, PEZZI: 8, IMPORTO: 9, NOTE: 10, STATO: 11, ANNULLATA_IL: 12 };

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
      .concat(['Pezzi', 'Importo €', 'Cliente', 'Stato', 'Annullata il']);
    v.getRange(1, 1, 1, head.length).setValues([head])
      .setFontWeight('bold').setBackground('#8B1E2D').setFontColor('#ffffff');
    v.setFrozenRows(1);
    v.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
    v.getRange('I:I').setNumberFormat('€ #,##0');
    v.getRange('L:L').setNumberFormat('dd/MM/yyyy HH:mm');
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
    else throw new Error('Azione non valida');

    SpreadsheetApp.flush();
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

  const st = stato_();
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
      if (padrino !== b.padrino) throw new Error('Puoi annullare solo le tue vendite');
      sh.getRange(r, COL.STATO).setValue('annullata');
      if (!sh.getRange(1, COL.ANNULLATA_IL).getValue()) {
        sh.getRange(1, COL.ANNULLATA_IL).setValue('Annullata il').setFontWeight('bold')
          .setBackground('#8B1E2D').setFontColor('#ffffff');
      }
      sh.getRange(r, COL.ANNULLATA_IL).setValue(new Date()).setNumberFormat('dd/MM/yyyy HH:mm');
      sh.getRange(r, 1, 1, COL.STATO).setFontColor('#999999').setFontLine('line-through');
      return;
    }
  }
  throw new Error('Vendita non trovata');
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
    const rows = sh.getRange(2, 1, n, COL.ANNULLATA_IL).getValues();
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
    vendite: vendite.slice(-150).reverse(),
    report: Object.keys(perGiorno).sort().map(k => perGiorno[k]),
    aggiornato: new Date().toISOString(),
  };
}

function config_() {
  const v = SpreadsheetApp.getActive().getSheetByName('Config').getRange('B1:B3').getValues();
  return { pin: String(v[0][0]), prezzo: Number(v[1][0]) || PREZZO_DEFAULT, aperte: v[2][0] };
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
