/** @OnlyCurrentDoc */
/**
 * FinFam 2.2 · script del foglio "FinFam DB"
 *
 * Come si installa (dettagli nella guida):
 *  1. Nel foglio: Estensioni > Apps Script. Cancella tutto il contenuto di Codice.gs e incolla questo file. Salva.
 *  2. Esegui il deployment > Nuovo deployment > tipo "App web":
 *     Esegui come: Me · Chi può accedere: Chiunque. Autorizza.
 *  3. Torna al foglio, ricaricalo, menu FinFam > Collega l'app.
 *
 * L'app parla solo con questo script, e solo se conosce la chiave di famiglia.
 * Lo script legge e scrive solo questo foglio.
 */

const FF_VER = '2.2.1';
const FOGLIO_VER = 3;        // versione delle note e dei controlli messi da "Aggiorna il foglio"
const SH = {
  MOV: 'Movimenti', CAT: 'Categorie', REG: 'Regole', BP: 'Buste paga', SALDI: 'Saldi',
  TIT: 'Titoli', INV: 'Investimenti', IMP: 'Impostazioni', RIEP: 'Riepilogo', CTRL: 'Controlli', CD: 'Conti deposito', RA: 'Riepilogo annuale'
};
const MC0 = 7;              // colonna G = primo mese in Saldi, Titoli, Riepilogo
const SALDI_R0 = 3;         // prima voce dei Saldi (riga 2 = cambio RMB)
const MOV_NCOL = 9;         // Data | Tipo | Categoria | Importo | Nota | Buoni | ID | Origine | Da controllare
const LINK_ROW = 23;        // Impostazioni!B23 = codice per collegare l'app
const CLOSED_CELL = 'B12';  // Impostazioni!B12 = mesi chiusi fino a (data)
const PROT_DESC = 'FinFam: mesi chiusi';
const FLAG = 'da controllare';
const TIPI = ['Spesa', 'Entrata', 'Trasferimento'];
const FMT_EUR = '#,##0.00 "€"';
/** Menu a tendina di ogni scheda: riga iniziale, numero di righe, colonna -> elenco di voci o intervallo. */
const LISTE = {
  'Movimenti': { r0: 2, n: 20000, c: { 2: ['Spesa', 'Entrata', 'Trasferimento'], 3: 'Categorie!B2:B81' } },
  'Buste paga': { r0: 2, n: 3000, c: { 2: 'Impostazioni!B2:B3', 3: ['Mensile', 'Tredicesima', 'Quattordicesima', 'Liquidazione TFR', 'Altro'] } },
  'Investimenti': { r0: 2, n: 3000, c: { 2: 'Titoli!A2:A21', 4: 'Impostazioni!B4:B6', 5: ['Acquisto', 'Vendita', 'Cedola', 'Bonifico', 'Prelievo', 'Tasse', 'Commissioni', 'Altra FEE'], 11: ['Sì', 'No'] } },
  'Saldi': { r0: 3, n: 298, c: { 1: ['Liquidità', 'Altri investimenti', 'Debiti', 'Immobili', 'Asset Cina'], 3: ['EUR', 'RMB'] } },
  'Conti deposito': { r0: 2, n: 999, c: { 2: 'Impostazioni!B26:B29' } },
  'Titoli': { r0: 2, n: 20, c: { 4: ['ETF', 'BTP', 'Obbligazione', 'Azione', 'Altro'], 5: ['Sì', 'No'] } },
  'Categorie': { r0: 2, n: 80, c: { 3: ['Spesa', 'Entrata', 'Trasferimento'], 4: ['Sì', 'No'] } },
  'Regole': { r0: 2, n: 499, c: { 2: 'Categorie!B2:B81' } }
};
const FMT_DATA = 'dd/MM/yyyy';
const INV_N = 3000, BP_N = 3000;   // ultime righe di Investimenti e Buste paga contate dal foglio
const BP_NCOL = 17;
const NDEP = 4, DEP_R0 = 26, CD_N = 1000, CHK_R = DEP_R0 + NDEP;   // conti deposito: nomi in Impostazioni B26..B29, righe 2..1000 della scheda
/** Controlli che segnalano dati ancora da inserire per il mese scorso (gli altri sono errori veri). */
const CTRL_MANCANTI = /^(Busta paga del mese mancante|Saldi del mese vuoti|Cambio RMB del mese mancante|Titoli posseduti senza prezzo del mese)/;
const GIORNO_MANCANTI = 16;  // i "mancanti" del mese scorso compaiono nell'app da questo giorno del mese

/* ============================== menu ============================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('FinFam')
    .addItem('Prepara il nuovo mese nei Saldi', 'preparaMese')
    .addItem('Chiudi il mese (con copia di sicurezza)', 'chiudiMese')
    .addItem('Riapri l\'ultimo mese chiuso', 'riapriMese')
    .addSeparator()
    .addItem('Proponi categorie (righe senza categoria)', 'proponiCategorie')
    .addItem('Conferma tutte le categorie proposte', 'confermaProposte')
    .addItem('Cerca possibili doppioni', 'cercaDoppioni')
    .addItem('Ripristina i menu a tendina', 'ripristinaTendine')
    .addItem('Ripara le formule (colonne grigie)', 'riparaFormule')
    .addSeparator()
    .addItem('Nascondi voci chiuse nei Saldi', 'nascondiChiuse')
    .addItem('Mostra tutte le voci dei Saldi', 'mostraTutte')
    .addSeparator()
    .addItem("Collega l'app", 'collegaApp')
    .addItem('Cambia chiave (scollega tutti i dispositivi)', 'nuovaChiave')
    .addSeparator()
    .addItem('Aggiorna il foglio (dopo un aggiornamento dello script)', 'aggiornaFoglio')
    .addToUi();
  try {
    if (Number(PropertiesService.getScriptProperties().getProperty('FINFAM_FOGLIO') || 0) < FOGLIO_VER) {
      SpreadsheetApp.getActive().toast('Lo script è stato aggiornato: usa una volta il menu FinFam > Aggiorna il foglio.', 'FinFam ' + FF_VER, 15);
    }
  } catch (e) { /* niente */ }
}

/** Quando incolli o scrivi in Movimenti: propone la categoria dove manca
 *  e toglie "da controllare" se cambi a mano una categoria proposta. */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet(), name = sh.getName();
    // un incolla normale (Ctrl+V) cancella i menu a tendina delle celle: li rimetto sulle righe toccate
    if (LISTE[name]) convalida_(sh, e.range.getRow(), e.range.getLastRow());
    if (name !== SH.MOV && name !== SH.BP && name !== SH.INV && name !== SH.CD) return;
    const r0 = Math.max(2, e.range.getRow()), r1 = e.range.getLastRow();
    if (r1 < r0 || r1 - r0 > 5000) return;
    const chiuso = mesiChiusi_();
    if (chiuso) {
      const tz = tz_();
      const toccati = sh.getRange(r0, 1, r1 - r0 + 1, 1).getValues().some(r => { const d = data_(r[0], tz); return d && d.slice(0, 7) <= chiuso; });
      if (toccati) SpreadsheetApp.getActive().toast('Stai modificando righe di un mese già chiuso (fino a ' + nomeYm_(chiuso) + '). Se è voluto va bene, altrimenti annulla con Ctrl+Z.', 'FinFam: mese chiuso', 10);
    }
    if (name !== SH.MOV) return;
    const c0 = e.range.getColumn(), c1 = e.range.getLastColumn();
    const n = r1 - r0 + 1;
    if (c0 <= 3 && c1 >= 3) {
      const vals = sh.getRange(r0, 1, n, MOV_NCOL).getValues();
      const flags = vals.map(r => [r[2] !== '' && r[8] === FLAG ? '' : r[8]]);
      if (vals.some(r => r[2] !== '' && r[8] === FLAG)) sh.getRange(r0, 9, n, 1).setValues(flags);
    }
    proponi_(sh, r0, n);
  } catch (err) {
    console.log('onEdit: ' + err);
  }
}

function preparaMese() {
  const ui = SpreadsheetApp.getUi();
  const sh = sheet_(SH.SALDI);
  const lastRow = Math.max(sh.getLastRow(), SALDI_R0), lastCol = sh.getLastColumn();
  const nRow = lastRow - SALDI_R0 + 1;
  const head = sh.getRange(1, MC0, 1, lastCol - MC0 + 1).getValues()[0];
  const data = sh.getRange(SALDI_R0, 1, nRow, lastCol).getValues();
  let last = -1;
  for (let j = 0; j < head.length; j++) {
    if (data.some(r => r[1] !== '' && r[MC0 - 1 + j] !== '')) last = j;
  }
  if (last < 0) {
    ui.alert('Prepara il nuovo mese', 'Nei Saldi non c\'è ancora nessun mese compilato. Compila a mano il primo mese, poi usa questo comando per i successivi.', ui.ButtonSet.OK);
    return;
  }
  const tgt = last + 1;
  if (tgt >= head.length || !(head[tgt] instanceof Date)) {
    ui.alert('Prepara il nuovo mese', 'Non ci sono altri mesi nella scheda Saldi.', ui.ButtonSet.OK);
    return;
  }
  const ymT = ym_(head[tgt]);
  if (ymT > ym_(new Date())) {
    ui.alert('Prepara il nuovo mese', 'Il mese di ' + nomeMese_(head[last]) + ' è già compilato. Il prossimo si prepara quando inizia ' + nomeMese_(head[tgt]) + '.', ui.ButtonSet.OK);
    return;
  }
  const ok = ui.alert('Prepara il nuovo mese',
    'Copio in ' + nomeMese_(head[tgt]) + ' i valori di ' + nomeMese_(head[last]) + ' per le voci ancora aperte, insieme al cambio RMB. Poi tu aggiorni solo quelli cambiati. Procedo?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const col = MC0 + tgt;
  const formulas = sh.getRange(SALDI_R0, col, nRow, 1).getFormulas();
  const out = data.map((r, i) => {
    if (formulas[i][0]) return [formulas[i][0]];
    const cur = r[col - 1];
    if (cur !== '' || r[1] === '') return [cur];
    return [attiva_(r, ymT) ? r[MC0 - 1 + last] : ''];
  });
  sh.getRange(SALDI_R0, col, nRow, 1).setValues(out);
  const fx = sh.getRange(2, col);
  if (fx.getValue() === '' && !fx.getFormula()) fx.setValue(sh.getRange(2, MC0 + last).getValue());
  sh.setActiveRange(sh.getRange(2, col, nRow + 1, 1));
  SpreadsheetApp.getActive().toast('Colonna di ' + nomeMese_(head[tgt]) + ' pronta: aggiorna i valori cambiati e il cambio RMB.', 'FinFam', 10);
}

function chiudiMese() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  const prima = mesiChiusi_();
  const ultimo = ymAdd_(ym_(new Date()), -1);
  const mese = prima ? ymAdd_(prima, 1) : ultimo;
  if (mese > ultimo) {
    ui.alert('Chiudi il mese', 'I mesi sono già chiusi fino a ' + nomeYm_(prima) + '. Il mese in corso si chiude quando è finito.', ui.ButtonSet.OK);
    return;
  }
  let avvisi = '';
  try {
    const ck = sheet_(SH.CTRL);
    const m = ck.getRange('E1').getValue();
    if (m instanceof Date && ym_(m) === mese) {
      const n = ck.getRange(2, 1, Math.max(1, ck.getLastRow() - 1), 2).getValues().filter(r => r[1] === 'Manca' || (typeof r[1] === 'number' && r[1] > 0)).length;
      if (n) avvisi = '\n\nAttenzione: nella scheda Controlli ci sono ' + n + ' cose da sistemare per questo mese.';
    }
  } catch (e) { /* niente controlli */ }
  const ok = ui.alert('Chiudi il mese',
    'Chiudo ' + nomeYm_(mese) + (prima ? '' : ' e tutti i mesi precedenti') + '.\n\n' +
    '1. Salvo una copia di sicurezza di tutto il foglio nel tuo Drive.\n' +
    '2. Le colonne dei mesi chiusi in Saldi e Titoli chiedono conferma prima di essere modificate.\n' +
    '3. Dall\'app non si possono più aggiungere o cambiare movimenti di quei mesi.\n\n' +
    'Se serve puoi sempre riaprire con FinFam > Riapri l\'ultimo mese chiuso. Procedo?' + avvisi, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  let copia = '';
  try {
    copia = ss.copy(ss.getName() + ' · copia di fine ' + nomeYm_(mese)).getName();
  } catch (e) {
    copia = '';
  }
  impostaChiusi_(mese);
  ui.alert('Chiudi il mese', nomeYm_(mese).replace(/^./, c => c.toUpperCase()) + ' è chiuso.' +
    (copia ? '\n\nCopia di sicurezza salvata nel tuo Drive: "' + copia + '".' : '\n\nNon sono riuscito a fare la copia di sicurezza: falla tu da File > Crea una copia.'), ui.ButtonSet.OK);
}

function riapriMese() {
  const ui = SpreadsheetApp.getUi();
  const chiuso = mesiChiusi_();
  if (!chiuso) { ui.alert('Riapri', 'Nessun mese è chiuso.', ui.ButtonSet.OK); return; }
  const ok = ui.alert('Riapri', 'Riapro ' + nomeYm_(chiuso) + '. I mesi prima restano chiusi. Procedo?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  impostaChiusi_(ymAdd_(chiuso, -1));
  SpreadsheetApp.getActive().toast(nomeYm_(chiuso) + ' è di nuovo aperto.', 'FinFam', 6);
}

/** Mesi chiusi fino a ym (compreso): scrive Impostazioni!B12 e rifà le protezioni con avviso. */
function impostaChiusi_(ym) {
  const im = sheet_(SH.IMP);
  im.getRange('A12:C12').setValues([['Mesi chiusi fino a', dataCella_(ym + '-01', tz_()), 'Lo scrive FinFam > Chiudi il mese. Dall\'app non si cambiano i mesi chiusi.']]);
  im.getRange(CLOSED_CELL).setNumberFormat('mmmm yyyy');
  [SH.SALDI, SH.TIT].forEach(n => {
    const sh = sheet_(n);
    sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => { if (p.getDescription() === PROT_DESC) p.remove(); });
    const head = sh.getRange(1, MC0, 1, sh.getLastColumn() - MC0 + 1).getValues()[0];
    let k = 0;
    while (k < head.length && head[k] instanceof Date && ym_(head[k]) <= ym) k++;
    if (k > 0) sh.getRange(2, MC0, sh.getMaxRows() - 1, k).protect().setDescription(PROT_DESC).setWarningOnly(true);
  });
}

/** 'yyyy-MM' dell'ultimo mese chiuso, oppure ''. */
function mesiChiusi_() {
  try {
    const v = sheet_(SH.IMP).getRange(CLOSED_CELL).getValue();
    return v instanceof Date ? ym_(v) : '';
  } catch (e) { return ''; }
}

function controllaAperto_(iso) {
  const c = mesiChiusi_(), m = String(iso || '').slice(0, 7);
  if (c && m && m <= c) throw new Error(nomeYm_(String(iso).slice(0, 7)).replace(/^./, x => x.toUpperCase()) + ' è un mese chiuso: per cambiarlo modifica direttamente il foglio (o riaprilo dal menu FinFam).');
}

function proponiCategorie() {
  const sh = sheet_(SH.MOV);
  const last = sh.getLastRow();
  if (last < 2) return;
  const n = proponi_(sh, 2, last - 1);
  SpreadsheetApp.getUi().alert('Proponi categorie',
    n ? 'Ho proposto la categoria per ' + n + ' righe. Sono evidenziate in giallo con "da controllare": se la proposta va bene usa "Conferma tutte le categorie proposte", altrimenti cambia la categoria a mano.'
      : 'Nessuna riga senza categoria ha una nota che corrisponde alle Regole.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function confermaProposte() {
  const sh = sheet_(SH.MOV);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rg = sh.getRange(2, 9, last - 1, 1);
  const v = rg.getValues();
  let n = 0;
  v.forEach(r => { if (r[0] === FLAG) { r[0] = ''; n++; } });
  if (n) rg.setValues(v);
  SpreadsheetApp.getActive().toast(n ? 'Confermate ' + n + ' categorie proposte.' : 'Non c\'erano proposte da confermare.', 'FinFam', 6);
}

function cercaDoppioni() {
  const sh = sheet_(SH.MOV), tz = tz_();
  const last = sh.getLastRow();
  if (last < 3) { SpreadsheetApp.getUi().alert('Nessun doppione trovato.'); return; }
  const v = sh.getRange(2, 1, last - 1, 5).getValues();
  const groups = {};
  v.forEach((r, i) => {
    if (r[0] === '' || r[3] === '') return;
    const d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy') : String(r[0]);
    const k = d + '|' + r[1] + '|' + num_(r[3]).toFixed(2);
    (groups[k] = groups[k] || []).push(i + 2);
  });
  const dup = Object.keys(groups).filter(k => groups[k].length > 1);
  if (!dup.length) { SpreadsheetApp.getUi().alert('Cerca possibili doppioni', 'Nessuna coppia di righe con stessa data, tipo e importo.', SpreadsheetApp.getUi().ButtonSet.OK); return; }
  const lines = dup.slice(0, 40).map(k => {
    const p = k.split('|');
    return 'Righe ' + groups[k].join(', ') + ': ' + p[0] + ' · ' + p[1] + ' · ' + p[2].replace('.', ',') + ' €';
  });
  if (dup.length > 40) lines.push('… e altri ' + (dup.length - 40) + ' gruppi.');
  SpreadsheetApp.getUi().alert('Possibili doppioni (' + dup.length + ')',
    'Righe con stessa data, tipo e importo. Possono essere giuste (es. due caffè), controllale:\n\n' + lines.join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function ripristinaTendine() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(LISTE).forEach(n => { const sh = ss.getSheetByName(n); if (sh) convalida_(sh, 1, sh.getMaxRows()); });
  ss.toast('Menu a tendina rimessi in tutte le schede.', 'FinFam', 6);
}

/** Rimette i menu a tendina della scheda sulle righe da r0 a r1. */
function convalida_(sh, r0, r1) {
  const L = LISTE[sh.getName()];
  if (!L) return;
  r0 = Math.max(r0, L.r0);
  r1 = Math.min(r1, L.r0 + L.n - 1, sh.getMaxRows());
  if (r1 < r0) return;
  Object.keys(L.c).forEach(col => {
    const v = L.c[col];
    const b = SpreadsheetApp.newDataValidation().setAllowInvalid(true);
    if (Array.isArray(v)) b.requireValueInList(v, true);
    else b.requireValueInRange(SpreadsheetApp.getActive().getRange(v), true);
    sh.getRange(r0, +col, r1 - r0 + 1, 1).setDataValidation(b.build());
  });
}

function nascondiChiuse() {
  const sh = sheet_(SH.SALDI);
  const last = sh.getLastRow();
  if (last < SALDI_R0) return;
  const v = sh.getRange(SALDI_R0, 1, last - SALDI_R0 + 1, 5).getValues();
  const now = ym_(new Date());
  let n = 0;
  v.forEach((r, i) => {
    if (r[4] instanceof Date && ym_(r[4]) <= now) { sh.hideRows(SALDI_R0 + i); n++; }
  });
  SpreadsheetApp.getActive().toast(n ? 'Nascoste ' + n + ' voci chiuse. I loro valori restano nei totali dei mesi passati.' : 'Nessuna voce ha il mese di chiusura (colonna E).', 'FinFam', 8);
}

function mostraTutte() {
  const sh = sheet_(SH.SALDI);
  sh.showRows(1, sh.getMaxRows());
  SpreadsheetApp.getActive().toast('Tutte le voci sono visibili.', 'FinFam', 5);
}

/* ===================== formule, note e controlli ===================== */

/** Rimette le formule delle colonne grigie (Investimenti N–Q, Buste paga Q), per esempio dopo un Taglia/Incolla. */
function riparaFormule() {
  const ui = SpreadsheetApp.getUi();
  try {
    const n = ripara_();
    ui.alert('Ripara le formule', 'Formule rimesse in Investimenti (colonne N–Q, ' + n[0] + ' righe), in Buste paga (colonna Q, ' + n[1] + ' righe)' +
      (n[2] ? ' e in Conti deposito (colonna I, ' + n[2] + ' righe)' : '') + '. I dati che hai scritto non sono stati toccati.', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Ripara le formule', String(e.message || e), ui.ButtonSet.OK);
  }
}

/** Scrive le formule; restituisce [righe Investimenti, righe Buste paga]. */
/* ===== Formule scritte dallo script, nella sintassi del foglio =====
   Nei fogli in italiano (e in molte altre lingue) Google vuole il punto e virgola tra gli argomenti e la virgola
   decimale anche nelle formule scritte dallo script: con la virgola mostra #ERROR!. Una prova su una cella decide. */
let FMODO_ = null, FPROVA_ = false;
function modoFormule_(cell) {
  if (FMODO_) return FMODO_;
  const prove = [['en', '=IF(1>0,0.5,0)'], ['it', '=IF(1>0;0,5;0)'], ['pv', '=IF(1>0;0.5;0)']];
  for (let i = 0; i < prove.length && !FMODO_; i++) {
    cell.setFormula(prove[i][1]);
    SpreadsheetApp.flush();
    if (cell.getValue() === 0.5) FMODO_ = prove[i][0];
  }
  FPROVA_ = !!FMODO_;
  return FMODO_ = FMODO_ || 'en';
}
/** Da formula "inglese" (virgole, punto decimale) alla sintassi del foglio. */
function locF_(f, m) {
  if (m === 'en' || typeof f !== 'string' || f[0] !== '=') return f;
  let out = '', q = '';
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (q) { out += ch; if (ch === q) q = ''; continue; }
    if (ch === '"' || ch === "'") { q = ch; out += ch; continue; }
    if (ch === ',') { out += ';'; continue; }
    if (ch === '.' && m === 'it' && /\d/.test(f[i - 1] || '') && /\d/.test(f[i + 1] || '')) { out += ','; continue; }
    out += ch;
  }
  return out;
}
function scriviF_(rg, f) {
  const m = modoFormule_(rg.getCell(1, 1));
  rg.setFormulas(f.map(r => r.map(x => locF_(x, m))));
  return rg;
}

function ripara_() {
  const iv = sheet_(SH.INV), bp = sheet_(SH.BP);
  if (String(iv.getRange(1, 14).getValue()).trim() !== 'Fattore prezzo' || String(iv.getRange(1, 17).getValue()).indexOf('Liquidit') < 0)
    throw new Error('Nella scheda Investimenti le colonne N–Q non hanno le intestazioni attese (Fattore prezzo … Δ Liquidità PAC). Forse è stata inserita o tolta una colonna: non tocco niente.');
  if (String(bp.getRange(1, 17).getValue()).trim() !== '% trattenute')
    throw new Error('Nella scheda Buste paga la colonna Q non si chiama "% trattenute". Forse è stata inserita o tolta una colonna: non tocco niente.');
  const cd = SpreadsheetApp.getActive().getSheetByName(SH.CD);
  if (cd && String(cd.getRange(1, 9).getValue()).trim() !== 'Interessi netti €')
    throw new Error('Nella scheda Conti deposito la colonna I non si chiama "Interessi netti €". Forse è stata inserita o tolta una colonna: non tocco niente.');
  const ni = Math.min(INV_N, iv.getMaxRows()) - 1, nb = Math.min(BP_N, bp.getMaxRows()) - 1;
  const fi = [], fb = [];
  for (let r = 2; r <= ni + 1; r++) {
    fi.push([
      '=IF(B' + r + '="","",IFERROR(IF(VLOOKUP(B' + r + ',Titoli!$A$2:$E$21,5,FALSE)="Sì",0.01,1),1))',
      '=IF(E' + r + '="Acquisto",IF(L' + r + '<>"",L' + r + ',N(F' + r + ')*N(G' + r + ')*N(N' + r + ')+N(H' + r + ')),0)',
      '=IF(E' + r + '="Acquisto",N(F' + r + '),IF(E' + r + '="Vendita",-N(F' + r + '),0))',
      '=IF(OR(E' + r + '="",K' + r + '="No"),0,IF(E' + r + '="Acquisto",-O' + r + ',IF(E' + r + '="Vendita",IF(L' + r + '<>"",L' + r + ',N(F' + r + ')*N(G' + r + ')*N(N' + r + ')-N(H' + r + ')),' +
      'IF(E' + r + '="Cedola",IF(L' + r + '<>"",L' + r + ',N(I' + r + ')-N(J' + r + ')),IF(E' + r + '="Bonifico",N(L' + r + '),-N(L' + r + '))))))'
    ]);
  }
  for (let r = 2; r <= nb + 1; r++) fb.push(['=IF(AND(E' + r + '<>"",N(G' + r + ')>0),1-E' + r + '/G' + r + ',"")']);
  if (ni > 0) scriviF_(iv.getRange(2, 14, ni, 4), fi);
  if (nb > 0) scriviF_(bp.getRange(2, 17, nb, 1), fb);
  let nc = 0;
  if (cd) {
    nc = Math.min(CD_N, cd.getMaxRows()) - 1;
    const fc = [];
    for (let r = 2; r <= nc + 1; r++) fc.push(['=IF(AND(E' + r + '="",F' + r + '="",G' + r + '=""),"",N(E' + r + ')-N(F' + r + ')-N(G' + r + '))']);
    if (nc > 0) scriviF_(cd.getRange(2, 9, nc, 1), fc);
  }
  return [ni, nb, nc];
}

/** Controlli aggiunti dopo la prima versione del foglio: [nome, formula, cosa fare]. */
const CTRL_NUOVI = [
  ['Acquisti o vendite senza prezzo',
    '=SUMPRODUCT(((Investimenti!$E$2:$E$3000="Acquisto")+(Investimenti!$E$2:$E$3000="Vendita"))*(Investimenti!$G$2:$G$3000=""))',
    'Scrivi il prezzo nella colonna G (per i BTP il prezzo ogni 100 nominali).'],
  ['Investimenti con fattore prezzo diverso dal titolo',
    '=IFERROR(SUMPRODUCT((Investimenti!$B$2:$B$3000<>"")*((Investimenti!$N$2:$N$3000=1)<>(COUNTIFS(Titoli!$A$2:$A$21,Investimenti!$B$2:$B$3000,Titoli!$E$2:$E$21,"Sì")=0))),"Formule rotte")',
    'La colonna N è stata sovrascritta o non torna con la colonna E della scheda Titoli: menu FinFam > Ripara le formule. Per i BTP la quantità è il valore nominale (es. 5000).'],
  ['Formule rotte in Investimenti o Buste paga',
    '=SUMPRODUCT(ISERROR(Investimenti!$N$2:$Q$3000)*1)+SUMPRODUCT(ISERROR(\'Buste paga\'!$Q$2:$Q$3000)*1)',
    'Di solito dopo un Taglia/Incolla: menu FinFam > Ripara le formule.'],
  // 2.2
  ['Conti deposito: righe senza mese o con conto non in elenco',
    "=SUMPRODUCT(('Conti deposito'!$B$2:$B$1000<>\"\")*(COUNTIF(Impostazioni!$B$26:$B$29,'Conti deposito'!$B$2:$B$1000)=0))" +
    "+SUMPRODUCT(((('Conti deposito'!$C$2:$C$1000<>\"\")+('Conti deposito'!$D$2:$D$1000<>\"\")+('Conti deposito'!$E$2:$E$1000<>\"\")" +
    "+('Conti deposito'!$F$2:$F$1000<>\"\")+('Conti deposito'!$G$2:$G$1000<>\"\"))>0)*((('Conti deposito'!$A$2:$A$1000=\"\")+('Conti deposito'!$B$2:$B$1000=\"\"))>0))",
    'Ogni riga ha il mese (es. 01/11/2026) e il conto scelto dal menu (i nomi di Impostazioni B26–B29).'],
  ['Conti deposito: saldo che non torna',
    x => '=IFERROR(SUMIFS(Riepilogo!$' + x.c0 + '$' + x.rowOf.dep_diff_n + ':$' + x.c1 + '$' + x.rowOf.dep_diff_n + ',Riepilogo!$' + x.c0 + '$1:$' + x.c1 + '$1,"<="&$E$1),"Formule rotte")',
    'Nella scheda Riepilogo, righe «differenza saldo»: trova il mese diverso da 0 e confronta il saldo in Saldi con le righe in Conti deposito.']
];

/** Aggiunge in fondo alla scheda Controlli quelli che mancano. Restituisce quanti ne ha aggiunti.
 *  x = { rowOf, c0, c1 } dal Riepilogo, per i controlli che leggono una sua riga. */
function nuoviControlli_(x) {
  const ck = sheet_(SH.CTRL);
  const last = Math.max(2, ck.getLastRow());
  const have = {};
  ck.getRange(2, 1, last - 1, 1).getValues().forEach((r, i) => { const n = String(r[0]).trim(); if (n) have[n] = i + 2; });
  let r = 1;
  ck.getRange(1, 1, last, 1).getValues().forEach((x, i) => { if (String(x[0]).trim()) r = i + 1; });
  let k = 0;
  CTRL_NUOVI.forEach(c => {
    if (typeof c[1] === 'function' && !(x && x.rowOf && x.rowOf.dep_diff_n)) return;
    const f = typeof c[1] === 'function' ? c[1](x) : c[1];
    if (have[c[0]]) { scriviF_(ck.getRange(have[c[0]], 2), [[f]]); return; }
    r++;
    ck.getRange(r, 1, 1, 3).setValues([[c[0], '', c[2]]]);
    scriviF_(ck.getRange(r, 2), [[f]]);
    try { ck.getRange(2, 1, 1, 3).copyTo(ck.getRange(r, 1, 1, 3), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* solo colori */ }
    k++;
  });
  return k;
}

/** Note sulle intestazioni: cosa scrivere in ogni colonna (le stesse della guida). */
const NOTE = {
  'Movimenti': ['Giorno del movimento.', 'Spesa, Entrata o Trasferimento. I trasferimenti (giroconti, ricariche, versamenti PAC, accredito stipendio) non contano né nelle entrate né nelle uscite.',
    'Dal menu (elenco della scheda Categorie). Se la lasci vuota e la nota corrisponde a una Regola, la propone il foglio.', 'Sempre positivo, anche per le spese.',
    'Testo libero. Le Regole cercano qui le parole per proporre la categoria.', 'Solo per le spese: la parte pagata con buoni pasto, non più dell\'importo.',
    'Lo scrive l\'app. Non toccarlo.', '"app" se la riga è stata inserita dall\'app.',
    'Lo scrive il foglio quando propone una categoria. Cancellalo quando hai verificato, o usa FinFam > Conferma tutte le categorie proposte.'],
  'Buste paga': ['Primo giorno del mese a cui si riferisce la busta (es. 01/11/2026). Tredicesima: dicembre.', 'EH o ZX (i nomi di Impostazioni B2 e B3).',
    'Mensile, Tredicesima, Quattordicesima, Liquidazione TFR o Altro.', 'Nome del datore di lavoro.', 'Netto a pagare: conta nelle Entrate.',
    'Retribuzione annua lorda.', 'Totale competenze: serve per la % trattenute.', 'Buoni pasto ricevuti in busta: contano nelle Entrate.',
    'Numero di ore di straordinario.', 'Importo dello straordinario.', 'Totale trattenute della busta.', 'Trattenute previdenziali e assistenziali.',
    'IRPEF e addizionali.', 'Arrotondamento del mese prima.', 'Arrotondamento del mese.',
    'TFR maturato nel mese: conta nel TFR. Per una liquidazione: Tipo "Liquidazione TFR" e importo negativo.', 'Formula: 1 − netto ÷ lordo. Non scriverci.'],
  'Saldi': ['Liquidità, Altri investimenti, Debiti, Immobili o Asset Cina: decide dove finisce la voce. Immobili e Asset Cina restano fuori dal Net Worth e entrano nel Net Worth totale.', 'Nome del conto, del debito o dell\'immobile.',
    'EUR o RMB. Le voci in RMB vengono moltiplicate per il cambio della riga 2.', 'Primo mese in cui il conto esiste. Vuoto = da sempre.',
    'Primo mese in cui il conto non esiste più. Serve per i controlli e per FinFam > Nascondi voci chiuse.', 'Note libere.',
    'Da qui in poi: il saldo a fine mese, un mese per colonna. Debiti: il residuo da pagare (il foglio lo sottrae). Riga 2: il cambio del mese, 1 RMB = … € (1 se i valori sono già in euro).'],
  'Titoli': ['Nome breve, es. SWDA: deve essere identico a quello usato in Investimenti.', 'Nome completo (informativo).', 'Informativo.',
    'ETF, BTP, Obbligazione, Azione o Altro (informativo).', 'Sì per BTP e obbligazioni quotate "a 100", No per ETF e azioni: decide come si calcola il controvalore.',
    'Informativo.', 'Da qui in poi: il prezzo di fine mese. Per i BTP il prezzo ogni 100 € nominali (es. 98,50). Se manca, vale l\'ultimo prezzo inserito o l\'ultimo prezzo di acquisto.'],
  'Investimenti': ['Giorno dell\'operazione.', 'Dal menu (scheda Titoli). Per Acquisto, Vendita e Cedola; vuoto per le altre operazioni.',
    'Solo informativo: puoi lasciarlo vuoto, il foglio usa la scheda Titoli.', 'PAC 1, PAC 2 o PAC 3 (i nomi di Impostazioni).',
    'Acquisto, Vendita, Cedola, Bonifico, Prelievo, Tasse, Commissioni o Altra FEE.',
    'Solo per Acquisto e Vendita: numero di quote. Per i BTP il valore nominale (es. 5000).', 'Solo per Acquisto e Vendita: prezzo di una quota. Per i BTP il prezzo ogni 100 nominali (es. 90,66).',
    'Commissioni di quell\'acquisto o vendita.', 'Solo per Cedola.', 'Solo per Cedola.', 'Vuoto o Sì di solito. No se l\'operazione non deve cambiare la liquidità del PAC.',
    'Quanto si è mosso davvero sul conto, sempre positivo (il segno lo mette il foglio). Obbligatorio per Bonifico, Prelievo, Tasse, Commissioni e Altra FEE. Per le altre, se lo scrivi vince sul calcolo.',
    'Nota libera.', 'Formula: 0,01 per i titoli "ogni 100 nominali", altrimenti 1. Non scriverci.', 'Formula: L, oppure quantità × prezzo × fattore + commissioni.',
    'Formula: + quote acquistate, − quote vendute.', 'Formula: quanto cambia la liquidità del PAC. La somma della colonna è la liquidità del PAC: per un saldo che c\'era già, metti un Bonifico iniziale.'],
  'Conti deposito': ['Il mese dell\'estratto: primo giorno del mese (es. 01/11/2026). Una riga per conto e per mese, solo nei mesi con movimenti o interessi.',
    'Dal menu: i nomi di Impostazioni B26–B29, identici alle voci della scheda Saldi (il saldo si prende da lì).',
    'Soldi messi sul conto deposito nel mese, in positivo.', 'Soldi tolti dal conto deposito nel mese, in positivo.',
    'Interessi lordi accreditati nel mese (di solito a fine trimestre).', 'Ritenuta fiscale sugli interessi (26%), in positivo.',
    'Imposta di bollo addebitata nel mese, in positivo.', 'Nota libera.', 'Formula: lordi − ritenute − bollo. Non scriverci.'],
  'Categorie': ['Per le spese: uno dei gruppi di Impostazioni, serve per le uscite per gruppo. Per entrate e trasferimenti è solo un\'etichetta.',
    'Il nome che compare nei menu. Cambiarlo non aggiorna i movimenti già scritti.', 'Spesa, Entrata o Trasferimento.', 'No per toglierla dai menu (anche dell\'app) tenendo lo storico.'],
  'Regole': ['Una parola o parte di parola, es. esselunga. Maiuscole e minuscole non contano. Uno spazio alla fine ("tim ") evita che trovi parole più lunghe.',
    'Dal menu. Vince la prima regola che trova la parola nella nota.']
};

function noteColonne_() {
  let n = 0;
  Object.keys(NOTE).forEach(name => {
    const sh = SpreadsheetApp.getActive().getSheetByName(name);
    if (!sh) return;
    const notes = NOTE[name];
    sh.getRange(1, 1, 1, notes.length).setNotes([notes]);
    n++;
  });
  return n;
}

/* ===================== 2.2: Asset Cina e Conti deposito ===================== */

const FMT_PCT = '0.0%';
const CD_HEAD = ['Mese', 'Conto', 'Versamenti €', 'Prelievi €', 'Interessi lordi €', 'Ritenute €', 'Bollo €', 'Nota', 'Interessi netti €'];

/** Lettera della colonna n (1 = A). */
function colL_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

/** Righe del Riepilogo aggiunte dalla 2.2, in fondo e nello stesso ordine del foglio nuovo:
 *  [sezione, voce, chiave, come si calcola, formula, formato]. Nella formula {c} è la colonna del mese,
 *  <<k>> la riga con chiave k nello stesso mese, <<p:k>> nel mese prima, <<s:k>> 11 mesi prima. */
function righe22_() {
  const SR = 'Saldi!{c}$3:{c}$300', SA = 'Saldi!$A$3:$A$300', SB = 'Saldi!$B$3:$B$300', SC = 'Saldi!$C$3:$C$300';
  const cd = c => "'Conti deposito'!$" + c + '$2:$' + c + '$' + CD_N;
  const saldo = sez => 'SUMIFS(' + SR + ',' + SA + ',"' + sez + '",' + SC + ',"EUR")+SUMIFS(' + SR + ',' + SA + ',"' + sez + '",' + SC + ',"RMB")*N(Saldi!{c}$2)';
  const out = [['Patrimonio', 'Asset Cina', 'asset_cina', 'Saldi, sezione Asset Cina (fuori dal Net Worth, dentro il Net Worth totale)',
    'IF(<<saldi_ok>>=1,' + saldo('Asset Cina') + ',"")', FMT_EUR]];
  const mese = (col, nm) => 'SUMIFS(' + cd(col) + ',' + cd('B') + ',' + nm + ',' + cd('A') + ',">="&{c}$1,' + cd('A') + ',"<"&EDATE({c}$1,1))';
  const fino = (col, nm) => 'SUMIFS(' + cd(col) + ',' + cd('B') + ',' + nm + ',' + cd('A') + ',"<"&EDATE({c}$1,1))';
  for (let k = 1; k <= NDEP; k++) {
    const nm = 'Impostazioni!$B$' + (DEP_R0 + k - 1), p = 'dep' + k;
    const lab = t => '=IF(' + nm + '="","",' + nm + '&" · ' + t + '")';
    const skip = 'OR(' + nm + '="",{c}$1>TODAY())';
    const first = 'MINIFS(' + cd('A') + ',' + cd('B') + ',' + nm + ')';
    const win = '{s}$1:{c}$1,">="&EOMONTH(' + first + ',-1)+1';
    out.push(['Conti deposito', lab('saldo'), p + '_saldo', 'Saldo della voce con lo stesso nome nella scheda Saldi',
      'IF(' + skip + ',"",IF(COUNTIFS(' + SB + ',' + nm + ',' + SR + ',"<>")=0,"",SUMIFS(' + SR + ',' + SB + ',' + nm + ')))', FMT_EUR]);
    [['C', 'versamenti', 'vers'], ['D', 'prelievi', 'prel'], ['E', 'interessi lordi', 'lordi'], ['F', 'ritenute', 'rit'], ['G', 'bollo', 'bollo']].forEach(x => {
      out.push(['Conti deposito', lab(x[1]), p + '_' + x[2], 'Scheda Conti deposito, colonna ' + x[0] + ', righe del mese', 'IF(' + skip + ',"",' + mese(x[0], nm) + ')', FMT_EUR]);
    });
    out.push(['Conti deposito', lab('interessi netti'), p + '_netti', 'Interessi lordi − ritenute − bollo del mese',
      'IF(' + skip + ',"",<<' + p + '_lordi>>-<<' + p + '_rit>>-<<' + p + '_bollo>>)', FMT_EUR]);
    out.push(['Conti deposito', lab('versato netto da sempre'), p + '_versato', 'Versamenti − prelievi fino al mese',
      'IF(' + skip + ',"",' + fino('C', nm) + '-' + fino('D', nm) + ')', FMT_EUR]);
    out.push(['Conti deposito', lab('interessi netti da sempre'), p + '_guad', 'Interessi lordi − ritenute − bollo fino al mese',
      'IF(' + skip + ',"",' + fino('E', nm) + '-' + fino('F', nm) + '-' + fino('G', nm) + ')', FMT_EUR]);
    out.push(['Conti deposito', lab('rendimento netto annuo'), p + '_pct',
      'Interessi netti degli ultimi 12 mesi ÷ saldo medio degli stessi mesi. Vuoto finché non ci sono 12 mesi di saldi dal primo mese della scheda Conti deposito',
      'IF(OR(' + skip + ',' + first + '=0,<<' + p + '_saldo>>=""),"",IFERROR(IF(COUNTIFS(<<s:' + p + '_saldo>>:<<' + p + '_saldo>>,">0",' + win + ')<12,"",' +
      '12*SUM(<<s:' + p + '_netti>>:<<' + p + '_netti>>)/SUM(<<s:' + p + '_saldo>>:<<' + p + '_saldo>>)),""))', FMT_PCT]);
    out.push(['Conti deposito', lab('differenza saldo'), p + '_diff',
      'Saldo − (saldo del mese prima + versamenti − prelievi + interessi netti): 0 se torna. Vuoto prima della prima riga in Conti deposito e prima del mese di Impostazioni B30',
      'IF(OR(' + skip + ',<<' + p + '_saldo>>="",<<p:' + p + '_saldo>>="",' + first + '=0,EDATE({c}$1,1)<=' + first + ',AND(N(Impostazioni!$B$' + CHK_R + ')>0,{c}$1<EOMONTH(Impostazioni!$B$' + CHK_R + ',-1)+1)),"",' +
      'ROUND(<<' + p + '_saldo>>-(<<p:' + p + '_saldo>>+<<' + p + '_vers>>-<<' + p + '_prel>>+<<' + p + '_netti>>),2))', FMT_EUR]);
  }
  const all = (f, j) => { const a = []; for (let k = 1; k <= NDEP; k++) a.push(f(k)); return a.join(j); };
  out.push(['Conti deposito', 'Conti deposito · interessi netti', 'dep_netti', 'Interessi netti del mese, tutti i conti deposito',
    'IF({c}$1>TODAY(),"",' + all(k => 'N(<<dep' + k + '_netti>>)', '+') + ')', FMT_EUR]);
  out.push(['Conti deposito', 'Conti deposito · saldi che non tornano', 'dep_diff_n', 'Quanti conti deposito hanno la differenza saldo diversa da 0 nel mese',
    'IF({c}$1>TODAY(),"",' + all(k => '(ABS(N(<<dep' + k + '_diff>>))>0.005)', '+') + ')', '0']);
  return out;
}

/** Sostituisce i segnaposto di una formula di righe22_() per il mese j. */
function risolvi_(t, j, cols, rowOf) {
  const c = cols[j], s = cols[Math.max(0, j - 11)];
  return t.replace(/<<([ps]:)?(\w+)>>/g, (m, pre, k) => {
    const row = rowOf[k];
    if (!row) throw new Error('Riepilogo: manca la riga con chiave ' + k);
    if (pre === 'p:') return j ? cols[j - 1] + row : '""';
    if (pre === 's:') return s + row;
    return c + row;
  }).replace(/\{c\}/g, c).replace(/\{s\}/g, s);
}

/** Crea la scheda Conti deposito se manca. true se l'ha creata. */
function contiDeposito_() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(SH.CD)) return false;
  const iv = ss.getSheetByName(SH.INV);
  const sh = iv ? ss.insertSheet(SH.CD, iv.getIndex()) : ss.insertSheet(SH.CD);
  if (sh.getMaxRows() < CD_N) sh.insertRowsAfter(sh.getMaxRows(), CD_N - sh.getMaxRows());
  sh.getRange(1, 1, 1, CD_HEAD.length).setValues([CD_HEAD]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#0F5C5C').setWrap(true);
  [12, 18, 12, 12, 13, 11, 10, 24, 13].forEach((w, i) => sh.setColumnWidth(i + 1, w * 7 + 10));
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.getRange(2, 1, CD_N - 1, 1).setNumberFormat(FMT_DATA);
  sh.getRange(2, 3, CD_N - 1, 5).setNumberFormat(FMT_EUR);
  sh.getRange(2, 9, CD_N - 1, 1).setNumberFormat(FMT_EUR).setBackground('#EEF2F2');
  sh.setTabColor('#0F5C5C');
  return true;
}

/** Scrive in Impostazioni (righe 25–29) i nomi dei conti deposito, presi dalle voci dei Saldi con "Santander" o "deposito".
 *  Restituisce i nomi scritti, oppure null se c'erano già. */
/** 2.2.1: Impostazioni riga 30, mese da cui controllare i saldi dei conti deposito (vuoto = da sempre). */
function impChk_() {
  const im = sheet_(SH.IMP), v = im.getRange(CHK_R, 1, 1, 3).getValues()[0];
  if (String(v[0]).trim() === 'Controlla conti deposito dal') return false;
  if (v.some(x => String(x).trim() !== '')) throw new Error('la riga ' + CHK_R + ' non è vuota: non la tocco. Spostala e rifai FinFam > Aggiorna il foglio.');
  im.getRange(CHK_R, 1, 1, 3).setValues([['Controlla conti deposito dal', '', 'Mese (es. 01/12/2026): prima di questo le differenze di saldo non vengono segnalate. Vuoto = da sempre.']]);
  im.getRange(CHK_R, 2).setNumberFormat('mm/yyyy');
  im.getRange(CHK_R, 3).setFontStyle('italic').setFontColor('#6B7280');
  return true;
}
function impDep_() {
  const im = sheet_(SH.IMP);
  const v = im.getRange(DEP_R0 - 1, 1, NDEP + 1, 3).getValues();
  if (String(v[0][0]).trim() === 'Conti deposito') return null;
  if (v.some(r => r.some(x => String(x).trim() !== '')))
    throw new Error('le righe ' + (DEP_R0 - 1) + '–' + (DEP_R0 + NDEP - 1) + ' non sono vuote: non le tocco. Spostale e rifai FinFam > Aggiorna il foglio.');
  const sd = sheet_(SH.SALDI), last = sd.getLastRow();
  const nomi = [];
  if (last >= SALDI_R0) sd.getRange(SALDI_R0, 2, last - SALDI_R0 + 1, 1).getValues().forEach(r => {
    const n = String(r[0]).trim();
    if (/santander|deposito/i.test(n) && nomi.indexOf(n) < 0 && nomi.length < NDEP) nomi.push(n);
  });
  const rows = [['Conti deposito', '', 'Nome identico alla voce della scheda Saldi: il saldo si prende da lì.']];
  for (let i = 0; i < NDEP; i++) rows.push(['Conto deposito ' + (i + 1), nomi[i] || '', '']);
  im.getRange(DEP_R0 - 1, 1, NDEP + 1, 3).setValues(rows);
  im.getRange(DEP_R0 - 1, 1).setFontWeight('bold');
  im.getRange(DEP_R0 - 1, 3).setFontStyle('italic').setFontColor('#6B7280');
  return nomi;
}

/** Riepilogo 2.2: aggiunge le righe che mancano, toglie "(con casa)/(senza casa)" e mette Asset Cina nel Net Worth totale.
 *  Restituisce { n: righe aggiunte, rowOf, cols, c0, c1 }. */
function riepilogo22_() {
  const rp = sheet_(SH.RIEP);
  const head = rp.getRange(1, MC0, 1, rp.getLastColumn() - MC0 + 1).getValues()[0];
  let nM = 0;
  while (nM < head.length && head[nM] instanceof Date) nM++;
  if (!nM) throw new Error('nel Riepilogo non trovo i mesi nella riga 1: non tocco niente.');
  const cols = [];
  for (let j = 0; j < nM; j++) cols.push(colL_(MC0 + j));
  const last = rp.getLastRow();
  const keys = rp.getRange(1, 3, last, 1).getValues().map(r => String(r[0]).trim());
  const rowOf = {};
  let lastKey = 1;
  keys.forEach((k, i) => { if (i && k) { rowOf[k] = i + 1; lastKey = i + 1; } });
  ['saldi_ok', 'nw', 'nw_tot', 'immobili'].forEach(k => { if (!rowOf[k]) throw new Error('nel Riepilogo manca la riga con chiave ' + k + ': non tocco niente.'); });
  const nuove = righe22_().filter(x => !rowOf[x[2]]);
  let r = lastKey;
  nuove.forEach(x => { rowOf[x[2]] = ++r; });
  if (r > rp.getMaxRows()) rp.insertRowsAfter(rp.getMaxRows(), r - rp.getMaxRows());
  nuove.forEach(x => {
    const rr = rowOf[x[2]];
    try { rp.getRange(rowOf.immobili, 1, 1, MC0 - 1 + nM).copyTo(rp.getRange(rr, 1, 1, MC0 - 1 + nM), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* solo formato */ }
    rp.getRange(rr, 1, 1, 4).setValues([[x[0], x[1], x[2], x[3]]]);
    rp.getRange(rr, MC0, 1, nM).setNumberFormat(x[5]);
  });
  righe22_().forEach(x => {
    if (String(x[1]).charAt(0) === '=') scriviF_(rp.getRange(rowOf[x[2]], 2), [[x[1]]]);
    scriviF_(rp.getRange(rowOf[x[2]], MC0, 1, nM), [cols.map((c, j) => '=' + risolvi_(x[4], j, cols, rowOf))]);
  });
  rp.getRange(rowOf.nw, 2).setValue('Net Worth');
  rp.getRange(rowOf.nw, 4).setValue('Liquidità conti + altri investimenti + titoli + liquidità PAC + TFR netto − debiti (senza Immobili e Asset Cina)');
  rp.getRange(rowOf.nw_tot, 2).setValue('Net Worth totale');
  rp.getRange(rowOf.nw_tot, 4).setValue('Net Worth + Immobili + Asset Cina');
  scriviF_(rp.getRange(rowOf.nw_tot, MC0, 1, nM), [cols.map(c =>
    '=IF(' + c + rowOf.saldi_ok + '=1,' + c + rowOf.nw + '+' + c + rowOf.immobili + '+' + c + rowOf.asset_cina + ',"")')]);
  return { n: nuove.length, rowOf: rowOf, cols: cols, c0: cols[0], c1: cols[nM - 1] };
}

/** Riepilogo annuale 2.2: aggiunge Asset Cina e gli interessi netti dei conti deposito. Restituisce quante righe ha aggiunto. */
function annuale22_(x) {
  const ra = SpreadsheetApp.getActive().getSheetByName(SH.RA);
  if (!ra) return 0;
  const last = Math.max(2, ra.getLastRow());
  const v = ra.getRange(1, 1, last, 2).getValues();
  const have = {};
  let lastKey = 1, noteR = 0;
  v.forEach((r, i) => {
    const k = String(r[1]).trim();
    if (i && k) { have[k] = i + 1; lastKey = i + 1; }
    if (/^Flussi \(/.test(String(r[0]))) noteR = i + 1;
  });
  const tutte = [['asset_cina', 'stock'], ['dep_netti', 'flow']], add = tutte.filter(a => !have[a[0]]);
  const years = ra.getRange(1, 3, 1, Math.max(1, ra.getLastColumn() - 2)).getValues()[0].filter(y => typeof y === 'number');
  const note = noteR && add.length ? String(v[noteR - 1][0]) : '';
  if (note) ra.getRange(noteR, 1).setValue('');
  const H = 'Riepilogo!$' + x.c0 + '$1:$' + x.c1 + '$1';
  const R = r => 'Riepilogo!$' + x.c0 + '$' + r + ':$' + x.c1 + '$' + r;
  const ok = x.rowOf.saldi_ok;
  let nuova = 0;
  tutte.forEach(a => {
    const r = x.rowOf[a[0]];
    let rr = have[a[0]];
    if (!rr) {
      rr = lastKey + 1 + nuova++;
      if (have.immobili) try { ra.getRange(have.immobili, 1, 1, 2 + years.length).copyTo(ra.getRange(rr, 1, 1, 2 + years.length), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) { /* solo formato */ }
      ra.getRange(rr, 1, 1, 2).setValues([['=Riepilogo!$B$' + r, a[0]]]);
    }
    if (!years.length) return;
    scriviF_(ra.getRange(rr, 3, 1, years.length), [years.map(y => a[1] === 'flow'
      ? '=SUMIFS(' + R(r) + ',' + H + ',">="&DATE(' + y + ',1,1),' + H + ',"<"&DATE(' + (y + 1) + ',1,1))'
      : '=IFERROR(INDEX(' + R(r) + ',MATCH(MAXIFS(' + H + ',' + R(ok) + ',1,' + H + ',">="&DATE(' + y + ',1,1),' + H + ',"<"&DATE(' + (y + 1) + ',1,1)),' + H + ',0)),"")')]).setNumberFormat(FMT_EUR);
  });
  if (note) ra.getRange(lastKey + add.length + 2, 1).setValue(note).setFontStyle('italic').setFontColor('#6B7280');
  return add.length;
}

/** Da usare una volta dopo aver incollato una nuova versione dello script. Non tocca i dati. */
function aggiornaFoglio() {
  const ui = SpreadsheetApp.getUi();
  const fatto = [];
  let ok = true, x = null;
  try { if (contiDeposito_()) fatto.push('Nuova scheda Conti deposito (dopo Investimenti): una riga per conto e per mese.'); } catch (e) { ok = false; fatto.push('Scheda Conti deposito: non riuscito (' + e.message + ').'); }
  try {
    const nomi = impDep_();
    if (nomi) fatto.push(nomi.length ? 'Impostazioni B26–B29, nomi dei conti deposito presi dai Saldi: ' + nomi.join(', ') + '. Se non sono giusti, cambiali lì (devono essere identici alle voci dei Saldi).'
      : 'Impostazioni B26–B29: scrivi i nomi dei conti deposito, identici alle voci dei Saldi.');
  } catch (e) { fatto.push('Impostazioni: ' + e.message); }
  try { if (impChk_()) fatto.push('Impostazioni B30 «Controlla conti deposito dal»: scrivi un mese per non segnalare più le differenze di saldo dei mesi prima.'); } catch (e) { fatto.push('Impostazioni: ' + e.message); }
  try {
    x = riepilogo22_();
    fatto.push('Riepilogo: Net Worth e Net Worth totale senza "(con casa)/(senza casa)"; il totale ora comprende Asset Cina' + (x.n ? '; aggiunte ' + x.n + ' righe (Asset Cina e conti deposito).' : '.'));
  } catch (e) { ok = false; fatto.push('Riepilogo: non riuscito (' + e.message + ').'); }
  if (x) try { const k = annuale22_(x); if (k) fatto.push('Riepilogo annuale: aggiunti Asset Cina e interessi dei conti deposito.'); } catch (e) { fatto.push('Riepilogo annuale: non riuscito (' + e.message + ').'); }
  try { noteColonne_(); fatto.push('Note sulle intestazioni delle colonne: passa il mouse (o tocca) sull\'intestazione per leggere cosa scrivere.'); } catch (e) { fatto.push('Note: non riuscito (' + e.message + ').'); }
  try { const k = nuoviControlli_(x); fatto.push(k ? 'Scheda Controlli: aggiunti ' + k + ' controlli.' : 'Scheda Controlli: già aggiornata.'); } catch (e) { fatto.push('Controlli: non riuscito (' + e.message + ').'); }
  try { ripara_(); fatto.push('Formule delle colonne grigie rimesse (Investimenti N–Q, Buste paga Q, Conti deposito I).'); } catch (e) { fatto.push('Formule: ' + e.message); }
  if (FMODO_ && !FPROVA_) fatto.push('ATTENZIONE: il foglio non ha accettato la formula di prova, potresti vedere #ERROR!. Scrivimi questo messaggio.');
  else if (FMODO_ && FMODO_ !== 'en') fatto.push('Formule scritte con il punto e virgola, come vuole il foglio in italiano.');
  try { Object.keys(LISTE).forEach(n => { const sh = SpreadsheetApp.getActive().getSheetByName(n); if (sh) convalida_(sh, 1, sh.getMaxRows()); }); fatto.push('Menu a tendina rimessi (in Saldi, colonna A, c\'è anche Asset Cina).'); } catch (e) { /* niente */ }
  if (ok) PropertiesService.getScriptProperties().setProperty('FINFAM_FOGLIO', String(FOGLIO_VER));
  ui.alert('Aggiorna il foglio', (ok ? 'Foglio aggiornato alla versione ' + FF_VER + '. I tuoi dati non sono stati toccati.'
    : 'Aggiornamento NON completato: i tuoi dati non sono stati toccati, ma l\'app continuerà a chiedere di aggiornare. Scrivimi cosa dice qui sotto.') + '\n\n• ' + fatto.join('\n• '), ui.ButtonSet.OK);
}

/* ===================== collegamento con l'app ===================== */

function collegaApp() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FINFAM_KEY')) p.setProperty('FINFAM_KEY', chiaveNuova_());
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  if (!/\/exec$/.test(url)) url = p.getProperty('FINFAM_URL') || '';
  const t = HtmlService.createTemplate(HTML_COLLEGA);
  t.url = url;
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(560).setHeight(520), "Collega l'app");
}

/** Chiamata dalla finestra "Collega l'app". */
function creaCodice(url) {
  url = String(url || '').trim();
  if (!/^https:\/\/script\.google\.com\/(a\/[^\/]+\/)?macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(url)) {
    throw new Error('L\'indirizzo deve iniziare con https://script.google.com/macros/s/ e finire con /exec. Lo trovi in Esegui il deployment > Gestisci deployment > App web.');
  }
  const p = PropertiesService.getScriptProperties();
  let key = p.getProperty('FINFAM_KEY');
  if (!key) { key = chiaveNuova_(); p.setProperty('FINFAM_KEY', key); }
  p.setProperty('FINFAM_URL', url);
  const code = 'FINFAM1:' + Utilities.base64Encode(url + '|' + key);
  const im = sheet_(SH.IMP);
  im.getRange(LINK_ROW, 1, 1, 3).setValues([['Codice per collegare l\'app', code, 'Copialo e incollalo nell\'app (Impostazioni > Collega). Chi ha questo codice legge i dati: non condividerlo fuori dalla famiglia.']]);
  return code;
}

function nuovaChiave() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Cambia chiave',
    'Tutti i telefoni e computer collegati smetteranno di funzionare finché non incolli il nuovo codice. Serve solo se pensi che il codice sia finito in mani sbagliate. Procedo?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  PropertiesService.getScriptProperties().setProperty('FINFAM_KEY', chiaveNuova_());
  sheet_(SH.IMP).getRange(LINK_ROW, 2).setValue('(chiave cambiata: usa FinFam > Collega l\'app)');
  collegaApp();
}

const HTML_COLLEGA = `<!DOCTYPE html><html><head><base target="_top"><style>
body{font:14px/1.45 Arial,sans-serif;color:#243442;margin:0 4px}
input,textarea{width:100%;box-sizing:border-box;font:13px monospace;padding:8px;border:1px solid #cfd8dc;border-radius:6px}
textarea{height:96px}button{background:#0f5c5c;color:#fff;border:0;border-radius:6px;padding:9px 14px;font-size:14px;cursor:pointer;margin-top:8px}
.err{color:#b3261e}.mute{color:#6b7a86;font-size:12px}ol{padding-left:18px}li{margin-bottom:6px}
</style></head><body>
<p><b>1. Indirizzo della web app</b><br><span class="mute">Se il campo è vuoto: Apps Script > Esegui il deployment > Gestisci deployment > copia "URL" della App web (finisce con /exec).</span></p>
<input id="url" value="<?= url ?>" placeholder="https://script.google.com/macros/s/.../exec">
<button id="b" onclick="go()">Crea il codice</button> <span id="msg"></span>
<div id="res" style="display:none">
<p><b>2. Il codice di collegamento</b> <span class="mute">(salvato anche in Impostazioni, cella B${LINK_ROW})</span></p>
<textarea id="code" readonly onclick="this.select()"></textarea>
<button onclick="cp()">Copia</button>
<ol class="mute">
<li>Su questo computer: apri l'app FinFam, Impostazioni (rotellina) > Collega, incolla il codice.</li>
<li>Su telefono e tablet: apri questo foglio nell'app Google Fogli, scheda Impostazioni, tieni premuto sulla cella B${LINK_ROW} > Copia. Poi apri l'app FinFam e incollalo.</li>
</ol></div>
<script>
function go(){var b=document.getElementById('b'),m=document.getElementById('msg');b.disabled=true;m.className='';m.textContent='Attendi…';
google.script.run.withSuccessHandler(function(c){b.disabled=false;m.textContent='Fatto.';document.getElementById('code').value=c;document.getElementById('res').style.display='block';})
.withFailureHandler(function(e){b.disabled=false;m.className='err';m.textContent=e.message;}).creaCodice(document.getElementById('url').value);}
function cp(){var t=document.getElementById('code');t.select();try{document.execCommand('copy');document.getElementById('msg').textContent='Copiato.';}catch(e){}}
if(document.getElementById('url').value)go();
</script></body></html>`;

/* ============================== web app ============================== */

function doGet() {
  return ContentService.createTextOutput('FinFam ' + FF_VER + ': lo script è attivo. Ora apri l\'app e incolla il codice di collegamento.');
}

function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('FINFAM_KEY');
    if (!key || !req || req.k !== key) {
      res = { ok: false, err: 'chiave', msg: 'Codice di collegamento non valido o cambiato. Ricollega l\'app dal menu FinFam del foglio.' };
    } else if (req.a === 'state') {
      res = stato_(req);
    } else if (req.a === 'mov') {
      res = { ok: true, mov: scanMov_(req.ms || []).mov, bp: scanBp_(req.ms || [], [], []).bp, ms: req.ms || [] };
    } else if (req.a === 'find') {
      res = Object.assign({ ok: true }, cercaMov_(String(req.q || '')));
    } else if (req.a === 'add') {
      res = aggiungi_(req);
    } else if (req.a === 'upd') {
      res = modifica_(req);
    } else if (req.a === 'del') {
      res = elimina_(req);
    } else {
      res = { ok: false, err: 'azione', msg: 'Richiesta non riconosciuta. Aggiorna l\'app.' };
    }
  } catch (err) {
    res = { ok: false, err: 'errore', msg: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/** Tutto quello che serve all'app in una sola chiamata. */
function stato_(req) {
  const ss = SpreadsheetApp.getActive(), tz = tz_();
  const curYm = ym_(new Date());
  const ms = (req.ms && req.ms.length) ? req.ms : [curYm, ymAdd_(curYm, -1)];
  // Impostazioni
  const imp = sheet_(SH.IMP).getRange(1, 1, DEP_R0 + NDEP - 1, 2).getValues();
  const s = r => String(imp[r - 1][1] === null ? '' : imp[r - 1][1]).trim();
  const settings = {
    p1: s(2), p2: s(3),
    pac: [s(4), s(5), s(6)].filter(x => x),
    gruppi: [14, 15, 16, 17, 18, 19, 20, 21].map(s).filter(x => x),
    dep: [26, 27, 28, 29].map(s).filter(x => x)
  };
  // Categorie e regole
  const cv = sheet_(SH.CAT).getDataRange().getValues().slice(1)
    .filter(r => String(r[1]).trim() !== '')
    .map(r => [String(r[0]).trim(), String(r[1]).trim(), String(r[2]).trim(), String(r[3]).trim() !== 'No']);
  const rv = sheet_(SH.REG).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => [String(r[0]).toLowerCase(), String(r[1]).trim()]);
  // Riepilogo
  const rp = sheet_(SH.RIEP);
  const rHead = rp.getRange(1, MC0, 1, rp.getLastColumn() - MC0 + 1).getValues()[0];
  let nM = 0;
  while (nM < rHead.length && rHead[nM] instanceof Date && ym_(rHead[nM]) <= curYm) nM++;
  const months = rHead.slice(0, nM).map(ym_);
  const rv2 = rp.getRange(2, 1, rp.getLastRow() - 1, MC0 - 1 + nM).getValues();
  const riep = [];
  rv2.forEach(r => {
    const k = String(r[2]).trim(), v = String(r[1]).trim();
    if (!k || !v || /^#/.test(v)) return;
    const pct = /_pct$/.test(k), dte = /_pxd$/.test(k);
    riep.push({
      k: k, s: String(r[0]).trim(), v: v, g: String(r[4]).trim(),
      x: r.slice(MC0 - 1).map(x => cella_(x, pct ? 4 : (/_qty$|_px$/.test(k) ? 4 : 2), dte, tz))
    });
  });
  // Saldi per voce (in euro)
  const sd = sheet_(SH.SALDI);
  const sLast = sd.getLastRow();
  const saldi = [];
  if (sLast >= SALDI_R0) {
    const fx = sd.getRange(2, MC0, 1, nM).getValues()[0];
    sd.getRange(SALDI_R0, 1, sLast - SALDI_R0 + 1, MC0 - 1 + nM).getValues().forEach(r => {
      const v = String(r[1]).trim();
      if (!v) return;
      const rmb = String(r[2]).trim() === 'RMB';
      saldi.push({
        s: String(r[0]).trim(), v: v, c: rmb ? 'RMB' : 'EUR',
        da: r[3] instanceof Date ? ym_(r[3]) : '', a: r[4] instanceof Date ? ym_(r[4]) : '',
        x: r.slice(MC0 - 1).map((x, j) => {
          if (typeof x !== 'number') return null;
          if (!rmb) return round_(x, 2);
          return typeof fx[j] === 'number' && fx[j] > 0 ? round_(x * fx[j], 2) : null;
        }),
        o: rmb ? r.slice(MC0 - 1).map(x => typeof x === 'number' ? round_(x, 2) : null) : undefined
      });
    });
  }
  // Controlli: gli errori sempre; i "mancanti" del mese scorso solo dal giorno 16 e finché il mese non è chiuso
  const ck = sheet_(SH.CTRL);
  const ckM = ck.getRange('E1').getValue();
  const cm = ckM instanceof Date ? ym_(ckM) : '';
  const chiuso = mesiChiusi_();
  const giorno = Number(Utilities.formatDate(adesso_(), tz, 'dd'));
  const mancantiOk = giorno >= GIORNO_MANCANTI && !(chiuso && cm && cm <= chiuso);
  let nasc = 0;
  const items = [];
  ck.getRange(2, 1, Math.max(1, ck.getLastRow() - 1), 3).getValues().forEach(r => {
    const n = String(r[0]).trim();
    if (!n || !daSistemare_(r[1])) return;
    const tipo = CTRL_MANCANTI.test(n) ? 'm' : 'e';
    if (tipo === 'm' && !mancantiOk) { nasc++; return; }
    items.push([n, typeof r[1] === 'number' ? r[1] : String(r[1]), tipo, String(r[2]).trim()]);
  });
  const ctrl = { m: cm, items: items, nasc: nasc, dal: GIORNO_MANCANTI };
  // Movimenti e buste paga (una sola lettura per scheda)
  const sm = scanMov_(ms);
  const sb = scanBp_(ms, months, [settings.p1, settings.p2]);
  const cnt = {};
  Object.keys(sm.cnt).forEach(m => { cnt[m] = sm.cnt[m].concat([0]); });
  Object.keys(sb.cnt).forEach(m => { (cnt[m] = cnt[m] || [0, 0, 0, 0])[3] = sb.cnt[m]; });
  const fv = Number(PropertiesService.getScriptProperties().getProperty('FINFAM_FOGLIO') || 0) >= FOGLIO_VER;
  return {
    ok: true, ver: FF_VER, fv: fv, at: new Date().toISOString(), nome: ss.getName(),
    set: settings, chiuso: chiuso, cats: cv, regole: rv, months: months, riep: riep, saldi: saldi, ctrl: ctrl,
    bpx: sb.bpx, cnt: cnt, mov: sm.mov, bp: sb.bp, ms: ms
  };
}

/** Esito di un controllo che chiede di sistemare qualcosa: "Manca", un numero > 0, o un errore della formula. */
function daSistemare_(v) {
  if (typeof v === 'number') return v > 0.0001;
  const s = String(v).trim();
  return s !== '' && s !== 'OK' && s !== '—' && s !== '-';
}

/** Data e ora di adesso (separata per le prove). */
function adesso_() { return new Date(); }

/* ============================== Movimenti ============================== */

function leggiMov_(ms) { return scanMov_(ms).mov; }

/** Legge Movimenti una volta: le righe dei mesi richiesti e quante righe ci sono per mese e tipo. */
function scanMov_(ms) {
  const sh = sheet_(SH.MOV), tz = tz_();
  const last = sh.getLastRow();
  const want = {};
  (ms || []).forEach(m => { want[m] = true; });
  const mov = [], cnt = {};
  if (last < 2) return { mov: mov, cnt: cnt };
  sh.getRange(2, 1, last - 1, MOV_NCOL).getValues().forEach((r, i) => {
    const m = movRec_(r, i + 2, tz);
    if (!m) return;
    const ym = m.d.slice(0, 7);
    if (want[ym]) mov.push(m);
    if (!ym) return;
    const c = cnt[ym] || (cnt[ym] = [0, 0, 0]);
    const k = TIPI.indexOf(m.t);
    if (k >= 0) c[k]++;
  });
  return { mov: mov, cnt: cnt };
}

/** Voci della scheda Buste paga: chiave, nome, colonna (da 0), unità, come si somma nel mese. */
const BP_CAMPI = [
  ['e', 'Netto', 4, 'eur'], ['ral', 'RAL', 5, 'eur', 'max'], ['lo', 'Lordo', 6, 'eur'], ['bu', 'Buoni pasto', 7, 'eur'],
  ['ho', 'Ore straordinario', 8, 'qty'], ['he', '€ straordinario', 9, 'eur'], ['tt', 'Totale trattenute', 10, 'eur'],
  ['pr', 'Trattenute prev./ass.', 11, 'eur'], ['fi', 'Ritenute fiscali', 12, 'eur'], ['ap', 'Arrotondamento precedente', 13, 'eur'],
  ['aa', 'Arrotondamento attuale', 14, 'eur'], ['tfr', 'TFR del mese', 15, 'eur']
];

/** Una riga di Buste paga come la vede l'app. null se la riga è vuota. */
function bpRec_(r, row, tz) {
  const d = data_(r[0], tz);
  if (!d && String(r[1]).trim() === '' && r[4] === '') return null;
  const o = { r: row, d: d, m: d.slice(0, 7), p: String(r[1]).trim(), t: String(r[2]).trim(), az: String(r[3]).trim() };
  BP_CAMPI.forEach(c => { const v = r[c[2]]; o[c[0]] = (v === '' || v === null || (typeof v === 'string' && !/\d/.test(v))) ? null : round_(num_(v), 2); });
  o.pc = typeof r[16] === 'number' && isFinite(r[16]) ? round_(r[16], 4) : null;
  return o;
}

/** Legge Buste paga una volta: righe dei mesi richiesti, quante per mese, e le serie mensili per persona (per Andamento). */
function scanBp_(ms, months, ordine) {
  const sh = sheet_(SH.BP), tz = tz_();
  const last = sh.getLastRow();
  const want = {}, MI = {};
  (ms || []).forEach(m => { want[m] = true; });
  (months || []).forEach((m, i) => { MI[m] = i; });
  const bp = [], cnt = {}, acc = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, BP_NCOL).getValues().forEach((r, i) => {
    const b = bpRec_(r, i + 2, tz);
    if (!b) return;
    if (want[b.m]) bp.push(b);
    if (b.m) cnt[b.m] = (cnt[b.m] || 0) + 1;
    const j = MI[b.m];
    if (j == null || !b.p) return;
    const a = acc[b.p] || (acc[b.p] = {});
    BP_CAMPI.forEach(c => {
      const v = b[c[0]];
      if (v == null) return;
      const x = a[c[0]] || (a[c[0]] = months.map(() => null));
      x[j] = c[4] === 'max' ? Math.max(x[j] == null ? v : x[j], v) : round_((x[j] || 0) + v, 2);
    });
  });
  const persone = (ordine || []).filter(p => acc[p]).concat(Object.keys(acc).filter(p => (ordine || []).indexOf(p) < 0));
  const bpx = [];
  persone.forEach(p => {
    const a = acc[p];
    BP_CAMPI.forEach(c => {
      if (a[c[0]] && a[c[0]].some(v => v)) bpx.push({ k: p + '|' + c[0], p: p, f: c[1], u: c[3], a: c[4] || 'sum', x: a[c[0]] });
    });
    if (a.e && a.lo) bpx.push({ k: p + '|pc', p: p, f: '% trattenute', u: 'pct', a: 'pct', x: (months || []).map((m, j) => a.lo[j] > 0 && a.e[j] != null ? round_(1 - a.e[j] / a.lo[j], 4) : null) });
  });
  return { bp: bp, cnt: cnt, bpx: bpx };
}

const CERCA_MAX = 1000;
const piega_ = s => String(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');

/** Cerca in tutti i mesi, in Movimenti e Buste paga. Tutte le parole devono esserci. Restituisce le righe più recenti. */
function cercaMov_(q) {
  q = piega_(q).trim();
  if (q.length < 2) return { mov: [], bp: [], tot: 0, lim: CERCA_MAX };
  const words = q.split(/\s+/), tz = tz_();
  const ok = txt => { const t = piega_(txt); return words.every(w => t.indexOf(w) >= 0); };
  const eurS = x => x == null ? '' : x.toFixed(2).replace('.', ',');
  const hit = [];
  const sh = sheet_(SH.MOV), last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, MOV_NCOL).getValues().forEach((r, i) => {
    const m = movRec_(r, i + 2, tz);
    if (m && ok(m.c + ' ' + m.n + ' ' + m.t + ' ' + eurS(m.a))) hit.push(m);
  });
  const bs = sheet_(SH.BP), lb = bs.getLastRow();
  if (lb >= 2) bs.getRange(2, 1, lb - 1, BP_NCOL).getValues().forEach((r, i) => {
    const b = bpRec_(r, i + 2, tz);
    if (b && ok('busta paga stipendio ' + b.p + ' ' + b.az + ' ' + b.t + ' ' + eurS(b.e))) { b.bp = 1; hit.push(b); }
  });
  hit.sort((a, b) => a.d < b.d ? 1 : a.d > b.d ? -1 : b.r - a.r);
  const top = hit.slice(0, CERCA_MAX);
  return {
    mov: top.filter(x => !x.bp),
    bp: top.filter(x => x.bp).map(x => { delete x.bp; return x; }),
    tot: hit.length, lim: CERCA_MAX
  };
}

/** Una riga di Movimenti come la vede l'app. null se la riga è vuota. */
function movRec_(r, row, tz) {
  if (r[0] === '' && r[3] === '' && r[2] === '') return null;
  return {
    r: row,
    d: data_(r[0], tz),
    t: String(r[1]).trim(),
    c: String(r[2]).trim(),
    a: round_(num_(r[3]), 2),
    n: String(r[4]).trim(),
    b: r[5] === '' ? 0 : round_(num_(r[5]), 2),
    id: String(r[6]).trim(),
    o: String(r[7]).trim(),
    f: String(r[8]).trim() === FLAG ? 1 : 0
  };
}

function impronta_(m) {
  return [m.d, m.t, m.c, Number(m.a || 0).toFixed(2), m.n, Number(m.b || 0).toFixed(2)].join('|');
}

function aggiungi_(req) {
  const rows = (req.rows || []).map(valida_);
  if (!rows.length) throw new Error('Nessun movimento da salvare.');
  rows.forEach(m => controllaAperto_(m.d));
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let saved = [];
  try {
    const sh = sheet_(SH.MOV), tz = tz_();
    const last = sh.getLastRow();
    const ids = {};
    if (last >= 2) sh.getRange(2, 7, last - 1, 1).getValues().forEach((r, i) => { if (r[0] !== '') ids[String(r[0])] = i + 2; });
    const todo = rows.filter(m => !ids[m.id]);     // già salvato? (richiesta ripetuta)
    saved = rows.filter(m => ids[m.id]).map(m => ids[m.id]);
    if (todo.length) {
      const r0 = Math.max(last, 1) + 1;
      if (r0 + todo.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), todo.length + 100);
      const vals = todo.map(m => [dataCella_(m.d, tz), m.t, m.c, m.a, m.n, m.b || '', m.id, 'app', '']);
      const rg = sh.getRange(r0, 1, todo.length, MOV_NCOL);
      rg.setValues(vals);
      sh.getRange(r0, 1, todo.length, 1).setNumberFormat(FMT_DATA);
      sh.getRange(r0, 4, todo.length, 1).setNumberFormat(FMT_EUR);
      sh.getRange(r0, 6, todo.length, 1).setNumberFormat(FMT_EUR);
      todo.forEach((m, i) => saved.push(r0 + i));
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const st = stato_(req);
  st.saved = saved;
  return st;
}

function modifica_(req) {
  const m = valida_(Object.assign({}, req.rec, { id: 'x' }));
  controllaAperto_(m.d);
  controllaAperto_(req.orig && req.orig.d || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheet_(SH.MOV), tz = tz_();
    const row = trovaRiga_(sh, req.r, req.orig, tz);
    sh.getRange(row, 1, 1, 6).setValues([[dataCella_(m.d, tz), m.t, m.c, m.a, m.n, m.b || '']]);
    const fl = sh.getRange(row, 9);
    if (fl.getValue() === FLAG) fl.setValue('');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return stato_(req);
}

function elimina_(req) {
  controllaAperto_(req.orig && req.orig.d || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheet_(SH.MOV), tz = tz_();
    const row = trovaRiga_(sh, req.r, req.orig, tz);
    sh.deleteRow(row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return stato_(req);
}

/** Ritrova la riga anche se nel frattempo il foglio è stato ordinato o modificato. */
function trovaRiga_(sh, row, orig, tz) {
  if (!orig) throw new Error('Dati della riga mancanti.');
  const fp = impronta_(orig);
  const last = sh.getLastRow();
  if (row >= 2 && row <= last) {
    const m = movRec_(sh.getRange(row, 1, 1, MOV_NCOL).getValues()[0], row, tz);
    if (m && impronta_(m) === fp) return row;
  }
  if (last < 2) throw new Error('La riga non esiste più nel foglio.');
  const v = sh.getRange(2, 1, last - 1, MOV_NCOL).getValues();
  let hit = [];
  v.forEach((r, i) => {
    const m = movRec_(r, i + 2, tz);
    if (m && impronta_(m) === fp) hit.push({ r: i + 2, id: m.id });
  });
  if (hit.length > 1 && orig.id) hit = hit.filter(h => h.id === orig.id);
  if (hit.length === 1) return hit[0].r;
  throw new Error(hit.length ? 'Ci sono più righe uguali nel foglio: modificala direttamente lì.' : 'La riga è stata cambiata o cancellata nel foglio. Ho ricaricato i dati: riprova.');
}

function valida_(m) {
  if (!m) throw new Error('Movimento vuoto.');
  const d = String(m.d || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) throw new Error('Data non valida.');
  const t = String(m.t || '');
  if (TIPI.indexOf(t) < 0) throw new Error('Tipo non valido: ' + t);
  const c = String(m.c || '').trim();
  if (!c) throw new Error('Manca la categoria.');
  const a = Number(m.a);
  if (!(a > 0) || a > 10000000) throw new Error('Importo non valido.');
  const b = Number(m.b || 0);
  if (b < 0 || b > a + 0.001) throw new Error('I buoni pasto non possono superare l\'importo.');
  return { d: d, t: t, c: c, a: round_(a, 2), n: String(m.n || '').trim().slice(0, 500), b: b ? round_(b, 2) : 0, id: String(m.id || '').slice(0, 40) };
}

/* ======================= proposta categorie ======================= */

/** Propone la categoria per le righe con data e nota ma senza categoria. Restituisce quante. */
function proponi_(sh, r0, n) {
  if (n <= 0) return 0;
  const v = sh.getRange(r0, 1, n, MOV_NCOL).getValues();
  const todo = v.some(r => r[2] === '' && String(r[4]).trim() !== '' && (r[0] !== '' || r[3] !== ''));
  if (!todo) return 0;
  const rules = sheet_(SH.REG).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => [String(r[0]).toLowerCase(), String(r[1]).trim()]);
  const tipo = {};
  sheet_(SH.CAT).getDataRange().getValues().slice(1).forEach(r => { if (r[1] !== '') tipo[String(r[1]).trim()] = String(r[2]).trim(); });
  let k = 0;
  const bc = v.map(r => [r[1], r[2]]), fl = v.map(r => [r[8]]);
  v.forEach((r, i) => {
    if (r[2] !== '' || (r[0] === '' && r[3] === '')) return;
    const nota = ' ' + String(r[4]).toLowerCase() + ' ';
    if (!nota.trim()) return;
    const hit = rules.find(x => nota.indexOf(x[0]) >= 0);
    if (!hit) return;
    bc[i][1] = hit[1];
    if (bc[i][0] === '' && tipo[hit[1]]) bc[i][0] = tipo[hit[1]];
    fl[i][0] = FLAG;
    k++;
  });
  if (k) {
    sh.getRange(r0, 2, n, 2).setValues(bc);
    sh.getRange(r0, 9, n, 1).setValues(fl);
  }
  return k;
}

/* ============================== utilità ============================== */

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Manca la scheda "' + name + '" nel foglio (è stata rinominata?).');
  return sh;
}

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }

function ym_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM'); }

function ymAdd_(ym, k) {
  const y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + k;
  const yy = y + Math.floor(m / 12), mm = ((m % 12) + 12) % 12 + 1;
  return yy + '-' + (mm < 10 ? '0' : '') + mm;
}

function nomeMese_(d) { return nomeYm_(ym_(d)); }

function nomeYm_(s) {
  const M = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'];
  return M[+s.slice(5, 7) - 1] + ' ' + s.slice(0, 4);
}

function attiva_(r, ymT) {
  const da = r[3] instanceof Date ? ym_(r[3]) : '', a = r[4] instanceof Date ? ym_(r[4]) : '';
  return (!da || da <= ymT) && (!a || a > ymT);
}

function num_(x) {
  if (typeof x === 'number') return x;
  const s = String(x).replace(/[€\s]/g, '');
  if (!s) return 0;
  const t = /,\d{1,2}$/.test(s) ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  const n = parseFloat(t);
  return isNaN(n) ? 0 : n;
}

function round_(x, d) { const p = Math.pow(10, d); return Math.round(x * p) / p; }

/** Valore di una cella del Riepilogo per l'app. */
function cella_(x, dec, isDate, tz) {
  if (x instanceof Date) return x.getFullYear() < 1990 ? null : Utilities.formatDate(x, tz, 'yyyy-MM-dd');
  if (typeof x !== 'number' || !isFinite(x)) return null;
  if (isDate) {
    if (x < 1) return null;
    return Utilities.formatDate(new Date(Math.round((x - 25569) * 86400000)), 'UTC', 'yyyy-MM-dd');
  }
  return round_(x, dec);
}

function data_(x, tz) {
  if (x instanceof Date) return Utilities.formatDate(x, tz, 'yyyy-MM-dd');
  const s = String(x).trim();
  let m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
  if (m) {
    const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  }
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : '';
}

function dataCella_(iso, tz) {
  return Utilities.parseDate(iso, tz, 'yyyy-MM-dd');
}

function chiaveNuova_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
}
