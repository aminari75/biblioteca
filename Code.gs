/**
 * Ponte tra l'app "La mia biblioteca" e il Google Sheet "Libri".
 * Installazione: Estensioni > Apps Script nel foglio, incolla tutto questo file,
 * cambia il PIN qui sotto, poi Esegui il deployment > Nuovo deployment > App web
 * (Esegui come: Me, Chi ha accesso: Chiunque). Copia l'URL che finisce con /exec.
 */
const PIN = 'CAMBIAMI';          // scegli un PIN tuo (lettere e numeri)
const FOGLIO_GLOBALE = 'GLOBALE';
const COLONNE = 9;               // AUTORE ... FORMATO

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (PIN === 'CAMBIAMI') return out_({ ok: false, error: 'Cambia il PIN nello script e rifai il deployment.' });
    if (String(req.pin || '') !== PIN) return out_({ ok: false, error: 'PIN errato' });
    if (req.action === 'list') return out_(lista_());
    if (req.action === 'add') return out_(aggiungi_(req.book || {}, !!req.force));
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
  books.forEach((b, i) => { index[norm_(b[0]) + '|' + norm_(b[2])] = i; });
  const macro = books.map(() => []);
  const sheets = [];
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === FOGLIO_GLOBALE) return;
    sheets.push(name);
    const n = sh.getLastRow();
    if (n < 2) return;
    sh.getRange(1, 1, n, 3).getDisplayValues().forEach(r => {
      const k = norm_(r[0]) + '|' + norm_(r[2]);
      const i = index[k];
      if (i !== undefined && macro[i].indexOf(name) < 0) macro[i].push(name);
    });
  });
  return { ok: true, sheets: sheets, books: books.map((b, i) => b.concat([macro[i].join('|')])), ts: new Date().toISOString() };
}

function aggiungi_(b, force) {
  const campi = ['autore', 'nascita', 'titolo', 'anno', 'genere', 'pagine', 'editore', 'annoPub', 'formato'];
  const v = campi.map(c => String(b[c] == null ? '' : b[c]).trim());
  if (!v[0] || !v[2]) return { ok: false, error: 'Autore e titolo sono obbligatori' };
  v[0] = v[0].toUpperCase(); v[2] = v[2].toUpperCase(); v[4] = v[4].toUpperCase(); v[8] = v[8].toUpperCase();
  const riga = v.map((x, i) => ([3, 5, 7].indexOf(i) >= 0 && /^\d+$/.test(x)) ? Number(x) : x);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const g = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FOGLIO_GLOBALE);
    const last = g.getLastRow();
    const dati = last > 1 ? g.getRange(2, 1, last - 1, 3).getDisplayValues() : [];
    const kNew = norm_(v[0]) + '|' + norm_(v[2]);
    if (!force && dati.some(r => norm_(r[0]) + '|' + norm_(r[2]) === kNew)) {
      return { ok: false, duplicate: true, error: 'Questo libro è già nel foglio' };
    }
    const cmp = (a1, t1, a2, t2) => {
      const A = norm_(a1), B = norm_(a2);
      if (A !== B) return A < B ? -1 : 1;
      const T = norm_(t1), U = norm_(t2);
      return T === U ? 0 : (T < U ? -1 : 1);
    };
    // prima riga esistente che va DOPO il nuovo libro
    let pos = last + 1;
    for (let i = 0; i < dati.length; i++) {
      if (cmp(dati[i][0], dati[i][2], v[0], v[2]) > 0) { pos = i + 2; break; }
    }
    // Inserisco sempre una riga "interna" ai dati, così gli intervalli delle formule
    // negli altri fogli (es. GLOBALE!A2:I2000) si allargano e includono il nuovo libro.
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
    SpreadsheetApp.flush();
    return { ok: true, row: pos };
  } finally {
    lock.releaseLock();
  }
}
