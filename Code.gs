/**
 * Ponte tra l'app "La mia biblioteca" e il Google Sheet "Libri".
 * Installazione: Estensioni > Apps Script nel foglio, incolla tutto questo file,
 * cambia il PIN qui sotto, poi Esegui il deployment > Nuovo deployment > App web
 * (Esegui come: Me, Chi ha accesso: Chiunque). Copia l'URL che finisce con /exec.
 */
const PIN = 'CAMBIAMI';          // scegli un PIN tuo (lettere e numeri)
const FOGLIO_GLOBALE = 'GLOBALE';
const COLONNE = 9;               // AUTORE ... FORMATO
const FOGLIO_TRAME = 'TRAME';    // trame inserite a mano dall'app (creato in automatico)
const FOGLIO_BIO = 'BIO_AUTORI'; // biografie degli autori (creato in automatico; NON il macrogenere Biografie)
const FOGLIO_LETTI = 'APP_LETTI'; // libri letti / non letti (creato in automatico)
const SERVIZIO_ = [FOGLIO_GLOBALE, FOGLIO_TRAME, FOGLIO_BIO, FOGLIO_LETTI].map(x => x.toUpperCase());

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (PIN === 'CAMBIAMI') return out_({ ok: false, error: 'Cambia il PIN nello script e rifai il deployment.' });
    if (String(req.pin || '') !== PIN) return out_({ ok: false, error: 'PIN errato' });
    if (req.action === 'list') return out_(lista_());
    if (req.action === 'add') return out_(aggiungi_(req.book || {}, !!req.force));
    if (req.action === 'update') return out_(aggiorna_(req));
    if (req.action === 'texts') return out_(testi_(Number(req.since) || 0));
    if (req.action === 'putTexts') return out_(salvaTesti_(req));
    return out_({ ok: false, error: 'Azione sconosciuta' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doGet() {
  return out_({ ok: true, info: 'Ponte biblioteca attivo. Usa l\'app.' });
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function norm_(s) {
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ').trim().toUpperCase();
}

function lista_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const g = ss.getSheetByName(FOGLIO_GLOBALE);
  const last = g.getLastRow();
  const rows = last > 1 ? g.getRange(2, 1, last - 1, COLONNE).getDisplayValues() : [];
  const books = rows.filter(r => r[2].trim() !== '');
  const index = {};
  // più edizioni dello stesso libro (stesso autore e titolo) ricevono tutte il macrogenere
  books.forEach((b, i) => { const k = norm_(b[0]) + '|' + norm_(b[2]); (index[k] = index[k] || []).push(i); });
  const macro = books.map(() => []);
  const sheets = [];
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (SERVIZIO_.indexOf(name.toUpperCase()) >= 0) return;
    sheets.push(name);
    const n = sh.getLastRow();
    if (n < 2) return;
    sh.getRange(1, 1, n, 3).getDisplayValues().forEach(r => {
      const k = norm_(r[0]) + '|' + norm_(r[2]);
      (index[k] || []).forEach(i => { if (macro[i].indexOf(name) < 0) macro[i].push(name); });
    });
  });
  return { ok: true, sheets: sheets, books: books.map((b, i) => b.concat([macro[i].join('|')])), ts: new Date().toISOString() };
}

const CAMPI_ = ['autore', 'nascita', 'titolo', 'anno', 'genere', 'pagine', 'editore', 'annoPub', 'formato'];
function riga_(b) {
  const v = CAMPI_.map(c => String(b[c] == null ? '' : b[c]).trim());
  v[0] = v[0].toUpperCase(); v[2] = v[2].toUpperCase(); v[4] = v[4].toUpperCase(); v[8] = v[8].toUpperCase();
  return v.map((x, i) => ([3, 5, 7].indexOf(i) >= 0 && /^\d+$/.test(x)) ? Number(x) : (/^[=+@]/.test(x) ? "'" + x : x));
}
function cmp_(a1, t1, a2, t2) {
  const A = norm_(a1), B = norm_(a2);
  if (A !== B) return A < B ? -1 : 1;
  const T = norm_(t1), U = norm_(t2);
  return T === U ? 0 : (T < U ? -1 : 1);
}
// Inserisce la riga in ordine alfabetico (autore, poi titolo), sempre "dentro" i dati,
// così gli intervalli delle formule negli altri fogli (es. GLOBALE!A2:I2000) la includono.
function inserisciOrdinato_(g, riga) {
  const last = g.getLastRow();
  const dati = last > 1 ? g.getRange(2, 1, last - 1, 3).getDisplayValues() : [];
  let pos = last + 1;
  for (let i = 0; i < dati.length; i++) {
    if (cmp_(dati[i][0], dati[i][2], riga[0], riga[2]) > 0) { pos = i + 2; break; }
  }
  if (last < 2) {
    g.getRange(2, 1, 1, COLONNE).setValues([riga]); pos = 2;
  } else if (pos > last) {
    g.insertRowBefore(last);
    g.getRange(last + 1, 1, 1, COLONNE).copyTo(g.getRange(last, 1, 1, COLONNE));
    g.getRange(last + 1, 1, 1, COLONNE).setValues([riga]);
    pos = last + 1;
  } else if (pos === 2) {
    g.insertRowAfter(2);
    g.getRange(2, 1, 1, COLONNE).copyTo(g.getRange(3, 1, 1, COLONNE));
    g.getRange(2, 1, 1, COLONNE).setValues([riga]);
  } else {
    g.insertRowBefore(pos);
    g.getRange(pos, 1, 1, COLONNE).setValues([riga]);
  }
  return pos;
}

function aggiungi_(b, force) {
  const riga = riga_(b);
  if (!riga[0] || !riga[2]) return { ok: false, error: 'Autore e titolo sono obbligatori' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const g = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FOGLIO_GLOBALE);
    const last = g.getLastRow();
    const dati = last > 1 ? g.getRange(2, 1, last - 1, 3).getDisplayValues() : [];
    const kNew = norm_(riga[0]) + '|' + norm_(riga[2]);
    if (!force && dati.some(r => norm_(r[0]) + '|' + norm_(r[2]) === kNew)) {
      return { ok: false, duplicate: true, error: 'Questo libro è già nel foglio' };
    }
    const pos = inserisciOrdinato_(g, riga);
    SpreadsheetApp.flush();
    return { ok: true, row: pos };
  } finally {
    lock.releaseLock();
  }
}

/** Modifica di un libro: la riga si trova per autore+titolo originali (non per numero di riga). */
function aggiorna_(req) {
  const o = req.orig || {}, riga = riga_(req.book || {});
  if (!riga[0] || !riga[2]) return { ok: false, error: 'Autore e titolo sono obbligatori' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const g = ss.getSheetByName(FOGLIO_GLOBALE);
    const last = g.getLastRow();
    const dati = last > 1 ? g.getRange(2, 1, last - 1, COLONNE).getDisplayValues() : [];
    const kOld = norm_(o.autore) + '|' + norm_(o.titolo), kNew = norm_(riga[0]) + '|' + norm_(riga[2]);
    // con più edizioni dello stesso libro scelgo la riga identica in tutti i campi; altrimenti la prima con autore+titolo
    const full = Array.isArray(o.riga) ? o.riga.map(x => String(x).trim()).join('\u0001') : null;
    let i = full ? dati.findIndex(r => r.map(x => String(x).trim()).join('\u0001') === full) : -1;
    if (i < 0) i = dati.findIndex(r => norm_(r[0]) + '|' + norm_(r[2]) === kOld);
    if (i < 0) return { ok: false, error: 'Libro non trovato nel foglio (forse è stato modificato altrove): premi Aggiorna e riprova.' };
    if (kNew !== kOld && !req.force && dati.some(r => norm_(r[0]) + '|' + norm_(r[2]) === kNew)) {
      return { ok: false, duplicate: true, error: 'Esiste già un altro libro con questo autore e titolo' };
    }
    const row = i + 2;
    const prima = i > 0 ? dati[i - 1] : null, dopo = i < dati.length - 1 ? dati[i + 1] : null;
    const alPosto = (!prima || cmp_(prima[0], prima[2], riga[0], riga[2]) <= 0) && (!dopo || cmp_(riga[0], riga[2], dopo[0], dopo[2]) <= 0);
    let pos = row;
    if (alPosto) {
      g.getRange(row, 1, 1, COLONNE).setValues([riga]);
    } else {
      g.deleteRow(row);                    // l'autore o il titolo cambiano posizione alfabetica
      pos = inserisciOrdinato_(g, riga);
    }
    // se cambiano autore o titolo, sposto anche la trama salvata
    if (kNew !== kOld) {
      const tr = ss.getSheetByName(FOGLIO_TRAME);
      if (tr && tr.getLastRow() > 1) {
        const v = tr.getRange(2, 1, tr.getLastRow() - 1, 2).getDisplayValues();
        const j = v.findIndex(r => norm_(r[0]) + '|' + norm_(r[1]) === kOld);
        if (j >= 0) {
          tr.getRange(j + 2, 1, 1, 2).setValues([[riga[0], riga[2]]]);
          tr.getRange(j + 2, SPEC_.plot.head.length).setValue(Date.now());
        }
      }
    }
    SpreadsheetApp.flush();
    return { ok: true, row: pos, moved: !alPosto };
  } finally {
    lock.releaseLock();
  }
}

/* ===== Trame e biografie condivise tra dispositivi =====
 * TRAME:     AUTORE, TITOLO, TRAMA, FONTE, TIPO, LINK, DATA, AGG
 * BIOGRAFIE: AUTORE, BIOGRAFIA, FONTE, TIPO, LINK, DATA, AGG
 * TIPO: MANUALE (scritta da te, mai sovrascritta), AUTO (trovata online), NONE (non trovata), CANCELLATA.
 * AGG: momento dell'ultima modifica (millisecondi), serve all'app per scaricare solo le novità.
 */
const SPEC_ = {
  plot: { name: FOGLIO_TRAME, head: ['AUTORE', 'TITOLO', 'TRAMA', 'FONTE', 'TIPO', 'LINK', 'DATA', 'AGG'], keys: 2, w: 3 },
  bio:  { name: FOGLIO_BIO,   head: ['AUTORE', 'BIOGRAFIA', 'FONTE', 'TIPO', 'LINK', 'DATA', 'AGG'], keys: 1, w: 2 },
  read: { name: FOGLIO_LETTI, head: ['AUTORE', 'TITOLO', 'LETTO', 'NOTE', 'TIPO', 'LINK', 'DATA', 'AGG'], keys: 2, w: 2 }
};

function foglio_(kind) {
  const sp = SPEC_[kind], ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(sp.name);
  const n = sp.head.length;
  if (!sh) {
    sh = ss.insertSheet(sp.name);
  } else {
    const h = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
    if (h[sp.keys + 2] === 'DATA') {           // formato della versione precedente: converto
      const last = sh.getLastRow();
      const old = last > 1 ? sh.getRange(2, 1, last - 1, sp.keys + 3).getDisplayValues() : [];
      const now = Date.now();
      const rows = old.filter(r => r[sp.keys].trim() !== '').map(r => r.slice(0, sp.keys + 2).concat(['MANUALE', '', r[sp.keys + 2], now]));
      sh.clear();
      if (rows.length) sh.getRange(2, 1, rows.length, n).setValues(rows);
    }
  }
  if (sh.getRange(1, 1).getDisplayValue() !== 'AUTORE' || sh.getRange(1, n).getDisplayValue() !== 'AGG') {
    sh.getRange(1, 1, 1, n).setValues([sp.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(sp.w, 600);
  }
  return sh;
}

function righe_(sh, n) {
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
}

function testi_(since) {
  migraBio_();
  const out = { ok: true, now: Date.now() };
  ['plot', 'bio', 'read'].forEach(kind => {
    const sp = SPEC_[kind];
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sp.name);
    const n = sp.head.length;
    out[kind] = sh ? righe_(sh, n).filter(r => Number(r[n - 1]) > since && String(r[0]).trim() !== '')
      .map(r => r.map((x, i) => i === n - 1 ? Number(x) : String(x))) : [];
  });
  return out;
}

function salvaTesti_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    migraBio_(true);
    const res = { ok: true, saved: 0, skipped: 0 };
    ['plot', 'bio', 'read'].forEach(kind => {
      const items = req[kind] || [];
      if (!items.length) return;
      const sp = SPEC_[kind], n = sp.head.length, sh = foglio_(kind);
      const rows = righe_(sh, n);
      const idx = {};
      rows.forEach((r, i) => { idx[r.slice(0, sp.keys).map(norm_).join('|')] = i; });
      const now = Date.now();
      const data = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      const nuove = [];
      items.forEach(it => {
        // it = [autore, (titolo), testo, fonte, tipo, link]
        const k = it.slice(0, sp.keys).map(norm_).join('|');
        const tipo = String(it[sp.keys + 2] || 'AUTO');
        const riga = it.slice(0, sp.keys + 4).map(x => { const s = String(x == null ? '' : x).slice(0, 49000); return /^[=+\-@]/.test(s) ? "'" + s : s; }).concat([data, now]);
        const i = idx[k];
        if (i !== undefined && i >= rows.length) { nuove[i - rows.length] = riga; res.saved++; return; }
        if (i !== undefined) {
          if (String(rows[i][sp.keys + 2]) === 'MANUALE' && tipo !== 'MANUALE' && tipo !== 'CANCELLATA') { res.skipped++; return; }
          sh.getRange(i + 2, 1, 1, n).setValues([riga]);
        } else {
          idx[k] = rows.length + nuove.length; nuove.push(riga);
        }
        res.saved++;
      });
      if (nuove.length) sh.getRange(sh.getLastRow() + 1, 1, nuove.length, n).setValues(nuove);
    });
    return res;
  } finally {
    lock.releaseLock();
  }
}

/** Una sola volta: la versione precedente scriveva le biografie per errore nel foglio macrogenere
 * "Biografie" (stesso nome). Sposto in BIO_AUTORI solo le righe scritte dallo script
 * (colonna D = AUTO/NONE/MANUALE/CANCELLATA) e ne svuoto le celle A:G, senza toccare le formule. */
function migraBio_(locked) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('bioMigrata') === '1') return;
  const lock = locked ? null : LockService.getScriptLock();
  if (lock) lock.waitLock(30000);
  try {
    if (props.getProperty('bioMigrata') === '1') return;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const vecchio = ss.getSheets().filter(s => s.getName().toUpperCase() === 'BIOGRAFIE')[0];
    if (vecchio && vecchio.getLastRow() > 0) {
      const last = vecchio.getLastRow();
      const v = vecchio.getRange(1, 1, last, 7).getValues();
      const tipi = ['AUTO', 'NONE', 'MANUALE', 'CANCELLATA'];
      const sposta = [], svuota = [];
      v.forEach((r, i) => {
        if (tipi.indexOf(String(r[3])) >= 0 && /^\d{12,}$/.test(String(r[6]).replace(/\.0$/, ''))) {
          svuota.push(i + 1);
          if (String(r[0]).trim()) sposta.push(r);
        }
      });
      if (sposta.length) {
        const sh = foglio_('bio');
        sh.getRange(sh.getLastRow() + 1, 1, sposta.length, 7).setValues(sposta);
      }
      svuota.forEach(n => vecchio.getRange(n, 1, 1, 7).clearContent());
    }
    props.setProperty('bioMigrata', '1');
  } finally {
    if (lock) lock.releaseLock();
  }
}
