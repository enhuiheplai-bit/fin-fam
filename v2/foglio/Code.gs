/** @OnlyCurrentDoc */
/**
 * FinFam 2.0 · script del foglio "FinFam DB"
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

const FF_VER = '2.0.0';
const SH = {
  MOV: 'Movimenti', CAT: 'Categorie', REG: 'Regole', BP: 'Buste paga', SALDI: 'Saldi',
  TIT: 'Titoli', INV: 'Investimenti', IMP: 'Impostazioni', RIEP: 'Riepilogo', CTRL: 'Controlli'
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
const FMT_DATA = 'dd/MM/yyyy';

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
    .addSeparator()
    .addItem('Nascondi voci chiuse nei Saldi', 'nascondiChiuse')
    .addItem('Mostra tutte le voci dei Saldi', 'mostraTutte')
    .addSeparator()
    .addItem("Collega l'app", 'collegaApp')
    .addItem('Cambia chiave (scollega tutti i dispositivi)', 'nuovaChiave')
    .addToUi();
}

/** Quando incolli o scrivi in Movimenti: propone la categoria dove manca
 *  e toglie "da controllare" se cambi a mano una categoria proposta. */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet(), name = sh.getName();
    if (name !== SH.MOV && name !== SH.BP && name !== SH.INV) return;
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
      res = { ok: true, mov: leggiMov_(req.ms || []) };
    } else if (req.a === 'find') {
      res = { ok: true, mov: cercaMov_(String(req.q || '')) };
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
  const imp = sheet_(SH.IMP).getRange(1, 1, 21, 2).getValues();
  const s = r => String(imp[r - 1][1] === null ? '' : imp[r - 1][1]).trim();
  const settings = {
    p1: s(2), p2: s(3),
    pac: [s(4), s(5), s(6)].filter(x => x),
    gruppi: [14, 15, 16, 17, 18, 19, 20, 21].map(s).filter(x => x)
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
  // Controlli
  const ck = sheet_(SH.CTRL);
  const ckM = ck.getRange('E1').getValue();
  const ctrl = {
    m: ckM instanceof Date ? ym_(ckM) : '',
    items: ck.getRange(2, 1, Math.max(1, ck.getLastRow() - 1), 2).getValues()
      .filter(r => String(r[0]).trim())
      .map(r => [String(r[0]), typeof r[1] === 'number' ? r[1] : String(r[1])])
  };
  return {
    ok: true, ver: FF_VER, at: new Date().toISOString(), nome: ss.getName(),
    set: settings, chiuso: mesiChiusi_(), cats: cv, regole: rv, months: months, riep: riep, saldi: saldi, ctrl: ctrl,
    mov: leggiMov_(ms), ms: ms
  };
}

/* ============================== Movimenti ============================== */

function leggiMov_(ms) {
  const sh = sheet_(SH.MOV), tz = tz_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const want = {};
  ms.forEach(m => { want[m] = true; });
  const v = sh.getRange(2, 1, last - 1, MOV_NCOL).getValues();
  const out = [];
  v.forEach((r, i) => {
    const m = movRec_(r, i + 2, tz);
    if (m && want[m.d.slice(0, 7)]) out.push(m);
  });
  return out;
}

function cercaMov_(q) {
  q = q.toLowerCase().trim();
  if (q.length < 2) return [];
  const sh = sheet_(SH.MOV), tz = tz_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const words = q.split(/\s+/);
  const v = sh.getRange(2, 1, last - 1, MOV_NCOL).getValues();
  const out = [];
  for (let i = v.length - 1; i >= 0 && out.length < 300; i--) {
    const m = movRec_(v[i], i + 2, tz);
    if (!m) continue;
    const txt = (m.c + ' ' + m.n + ' ' + m.t + ' ' + m.a.toFixed(2).replace('.', ',')).toLowerCase();
    if (words.every(w => txt.indexOf(w) >= 0)) out.push(m);
  }
  return out;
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
