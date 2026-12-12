/* Sync.gs - collegamento tra l'app installata sul dispositivo e il foglio.
   File da AGGIUNGERE al progetto: non modifica il codice esistente.
   L'app lavora senza rete e, quando torna, invia le operazioni fatte e riceve i dati aggiornati. */
const SY_OPS = 'App_Sync', SY_DATA = 'App_Dati';
const SY_WRITE = /(Save|Delete|Receive|Waste|Take|UpdateMin|Inventory|AddSection|Move|RegisterSale|VoidSale|Done|Undo|Void|Reorder|Status|Close|Import)$/;
/* cosa serve per scrivere i dati della nuova cassa/magazzino: [area, livello] */
const SY_PERM = { sales: ['cassa', 1], closes: ['cassa', 1], mov: ['cassa', 1], log: ['cassa', 1], prods: ['cassa', 2], cats: ['cassa', 2], mods: ['cassa', 2], items: ['mag', 2], sups: ['mag', 2], cfg: ['mag', 2] };

function doPost(e) {
  let out;
  try { out = { ok: true, data: syHandle_(JSON.parse(e.postData.contents)) }; }
  catch (x) { out = { ok: false, error: String(x && x.message || x) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function syHandle_(q) {
  ensureAll_();
  if (q.do === 'code') return authRequest(q.email);
  if (q.do === 'login') return authVerify(q.email, q.code, q.device, q.password);
  if (q.do === 'sync') { const ctx = auth_(q.token); return withLock_(30000, function () { return sySync_(ctx, q); }); }
  if (q.do === 'call') return api(q.token, q.fn, q.args);          // funzioni che richiedono la rete (PDF, inviti)
  throw new Error('Richiesta non valida.');
}

function sySheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); }
  return sh;
}
/* qualsiasi permesso su almeno un'attività, per l'area e il livello richiesti */
function syCan_(ctx, area, min) {
  return readActs_().some(function (a) { return a.active && lvl_(ctx, a.id, area) >= min; });
}

/* Riesegue un'operazione fatta senza rete, con l'ora e gli ID che aveva sul dispositivo. */
function syRun_(ctx, op) {
  if (!SY_WRITE.test(op.fn) || !Object.prototype.hasOwnProperty.call(H_, op.fn)) throw new Error('Funzione non ammessa: ' + op.fn);
  const RealDate = Date, realId = newId_;
  const t = Math.min(Number(op.t) || RealDate.now(), RealDate.now());
  let n = 0;
  function OpDate(a, b, c, d, e, f, g) {
    switch (arguments.length) {
      case 0: return new RealDate(t);
      case 1: return new RealDate(a);
      default: return new RealDate(a, b, c === undefined ? 1 : c, d || 0, e || 0, f || 0, g || 0);
    }
  }
  OpDate.prototype = RealDate.prototype; OpDate.now = function () { return t; }; OpDate.parse = RealDate.parse; OpDate.UTC = RealDate.UTC;
  try {
    Date = OpDate;
    newId_ = function (p) { return p + String(op.id).slice(0, 12) + (n++); };
    H_[op.fn].apply(null, [ctx].concat(op.args || []));
  } finally { Date = RealDate; newId_ = realId; }
}

function sySync_(ctx, q) {
  const log = sySheet_(SY_OPS, ['ID operazione', 'Ora', 'Email', 'Funzione', 'Errore']);
  const done = {};
  rows_(log, 1).forEach(function (r) { done[String(r[0])] = true; });
  const errors = [];
  (q.ops || []).forEach(function (op) {
    if (done[op.id]) return;                                       // già arrivata: non si ripete
    let err = '';
    try { syRun_(ctx, op); } catch (x) { err = String(x && x.message || x); errors.push({ id: op.id, fn: op.fn, error: err }); }
    log.appendRow([op.id, new Date(op.t), ctx.email, op.fn, err]);
    done[op.id] = true;
  });
  const recs = syRecords_(ctx, q.recs || [], Number(q.since) || 0, errors);
  return { errors: errors, recs: recs.list, rev: recs.rev, sheets: q.full === false ? null : sySnapshot_(ctx), me: boot_(ctx) };
}

/* Dati della nuova cassa e magazzino: una riga per elemento. Vince la modifica più recente. */
function syRecords_(ctx, incoming, since, errors) {
  const sh = sySheet_(SY_DATA, ['Tipo', 'ID', 'Dati', 'Modificato', 'Rev', 'Email']);
  const rows = rows_(sh, 6), at = {};
  let rev = 0;
  rows.forEach(function (r, i) { at[r[0] + '|' + r[1]] = i; rev = Math.max(rev, Number(r[4]) || 0); });
  const touched = {};
  incoming.forEach(function (x) {
    const need = SY_PERM[x.c];
    if (!need || !syCan_(ctx, need[0], need[1])) { errors.push({ id: x.id, fn: x.c, error: 'DENIED' }); return; }
    const k = x.c + '|' + x.id, i = at[k], old = i === undefined ? null : rows[i];
    if (old && Number(old[3]) >= Number(x.t)) return;
    const json = x.del ? '' : JSON.stringify(x.v);
    if (json.length > 49000) { errors.push({ id: x.id, fn: x.c, error: 'Dato troppo grande (foto?)' }); return; }
    if (x.c === 'sales' && !x.del) syBook_(old && old[2] ? JSON.parse(old[2]) : null, x.v);
    const row = [x.c, x.id, json, Number(x.t), ++rev, ctx.email];
    if (i === undefined) { at[k] = rows.length; rows.push(row); sh.appendRow(row); }
    else { rows[i] = row; sh.getRange(i + 2, 1, 1, 6).setValues([row]); }
    if (x.c === 'mov' && x.v) touched[x.v.item] = true;
  });
  syStock_(rows, touched);
  const list = rows.filter(function (r) { return Number(r[4]) > since; }).map(function (r) {
    return { c: String(r[0]), id: String(r[1]), v: r[2] ? JSON.parse(r[2]) : null, del: !r[2], t: Number(r[3]) };
  });
  return { list: list, rev: rev };
}

/* Le vendite finiscono in Cassa_Vendite, così statistiche e report restano quelli di prima. */
function syBook_(old, sale) {
  const sh = S_(SH_SALES);
  if (!old) {
    (sale.rows || []).forEach(function (r) { const c = r.slice(); c[0] = new Date(sale.ts); c[10] = sale.void ? 'SI' : ''; sh.appendRow(c); });
  } else if (sale.void && !old.void) {
    rows_(sh, 2).forEach(function (r, i) { if (String(r[1]) === sale.id) sh.getRange(i + 2, 11).setValue('SI'); });
  }
}

/* Riporta la quantità aggiornata nel foglio magazzino, solo per gli articoli movimentati. */
function syStock_(rows, touched) {
  if (!Object.keys(touched).length) return;
  const items = {}, tot = {};
  rows.forEach(function (r) {
    if (!r[2]) return;
    const v = JSON.parse(r[2]);
    if (r[0] === 'items') items[r[1]] = v;
    if (r[0] === 'mov' && touched[v.item]) tot[v.item + '|' + v.act] = (tot[v.item + '|' + v.act] || 0) + Number(v.q);
  });
  Object.keys(tot).forEach(function (k) {
    const p = k.split('|'), it = items[p[0]], ref = it && it.sheetRef && it.sheetRef[p[1]];
    if (!ref) return;
    const sh = SpreadsheetApp.getActive().getSheetByName(ref.sheet);
    if (!sh) return;
    const row = findRow_(sh, ref.id, 1);
    if (row) sh.getRange(row, 6).setValue(Math.round(tot[k] / ref.factor * 1000) / 1000);
  });
}

/* Copia dei fogli da tenere sul dispositivo, limitata a quello che la persona può vedere. Mai le sessioni. */
function sySnapshot_(ctx) {
  const acts = readActs_(), admin = ctx.user.role === 'admin';
  const has = function (area, min) { return syCan_(ctx, area, min || 1); };
  const out = {};
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    const n = sh.getName();
    let ok = false, mine = null;
    if (n === 'App_Attivita') ok = true;
    else if (n === 'App_Utenti') { ok = true; if (!admin) mine = 0; }
    else if (n === 'App_Turni') { ok = true; if (!has('turni', 2)) mine = 2; }
    else if (n === 'App_Costi') ok = has('stats');
    else if (n === 'Cassa_Categorie' || n === 'Cassa_Prodotti' || n === 'Cassa_Vendite') ok = has('cassa') || has('stats');
    else if (n === 'Movimenti' || acts.some(function (a) { return (a.sheet || '') === n; }) || /^Magazzino/.test(n)) ok = has('mag') || has('cassa');
    else if (n.indexOf('HACCP_') === 0) ok = admin || acts.some(function (a) { return n.slice(-a.id.length - 1) === '_' + a.id && lvl_(ctx, a.id, 'haccp') > 0; });
    if (!ok) return;
    const last = sh.getLastRow(), cols = sh.getLastColumn();
    if (!last || !cols) { out[n] = []; return; }
    let v = sh.getRange(1, 1, last, cols).getValues();
    if (mine !== null) v = v.filter(function (r, i) { return !i || normEmail_(r[mine]) === ctx.email; });
    out[n] = v.map(function (r) { return r.map(function (c) { return Object.prototype.toString.call(c) === '[object Date]' ? { $d: c.getTime() } : c; }); });
  });
  return out;
}
