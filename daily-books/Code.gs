/**
 * Daily books v2 (back end 2.1.0): Google Sheets back end with products, stock and real profit.
 *
 * FIRST TIME
 * 1. Paste this whole file into Extensions > Apps Script (replace what is there).
 * 2. Pick "setup" in the function menu and click Run. Allow the permissions.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 4. Copy the Web app URL and paste it into the Daily books app.
 *
 * UPDATING FROM v1
 * Paste this file over the old one, save, run "setup" once, then
 * Deploy > Manage deployments > pencil > Version: New version > Deploy.
 * Your existing entries are kept; a Products tab is added.
 *
 * Optional: Project Settings > Script properties > CLAUDE_API_KEY adds a short
 * note from Claude to the daily email.
 */

const BACKEND_VERSION = '2.1.0';
const TZ = 'Africa/Lagos';
const ENTRY_HEADERS = ['ID', 'Date', 'Type', 'Category', 'Amount', 'Paid by', 'Note', 'Recorded by', 'Created at', 'Item ID', 'Item', 'Qty', 'Unit cost'];
const PRODUCT_HEADERS = ['ID', 'Name', 'Kind', 'Category', 'Unit', 'Cost price', 'Selling price', 'Stock', 'Reorder level', 'Active'];
const NE = ENTRY_HEADERS.length, NP = PRODUCT_HEADERS.length;
const TYPES = ['sale', 'income', 'expense', 'stock', 'adjust'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name); }
function dayStr_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function today_() { return dayStr_(new Date()); }
function daysAgo_(n) { const d = new Date(); d.setDate(d.getDate() - n); return dayStr_(d); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function naira_(n) { return (n < 0 ? '-' : '') + '₦' + Math.abs(Math.round(n || 0)).toLocaleString('en-US'); }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function clean_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max || 140); }

/* ---------- setup and migration ---------- */
function setup() {
  ensureSchema_(true);
  scheduleSummary_();
  Logger.log('Setup done. Deploy (or redeploy a New version of) the web app.');
}

function ensureSchema_(seed) {
  const ss = ss_();
  let e = sheet_('Entries');
  if (!e) { e = ss.insertSheet('Entries'); e.appendRow(ENTRY_HEADERS); e.setFrozenRows(1); }
  else if (e.getLastColumn() < NE) e.getRange(1, 1, 1, NE).setValues([ENTRY_HEADERS]);
  let s = sheet_('Staff');
  if (!s) {
    s = ss.insertSheet('Staff');
    s.getRange('B:B').setNumberFormat('@');
    s.getRange(1, 1, 4, 3).setValues([['Name', 'PIN', 'Role'], ['Owner', '1234', 'owner'], ['Chidi', '1111', 'staff'], ['Amaka', '2222', 'staff']]);
    s.setFrozenRows(1);
  }
  let st = sheet_('Settings');
  if (!st) {
    st = ss.insertSheet('Settings');
    st.getRange(1, 1, 4, 2).setValues([['Setting', 'Value'], ['Business name', 'DEGPERFCTIONS'], ['Owner email', Session.getEffectiveUser().getEmail()], ['Close time (hour, 0-23)', 20]]);
    st.setFrozenRows(1);
  }
  let p = sheet_('Products');
  const newProducts = !p;
  if (!p) { p = ss.insertSheet('Products'); p.appendRow(PRODUCT_HEADERS); p.setFrozenRows(1); }
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (seed && newProducts && p.getLastRow() === 1) seedProducts_();
  if (seed && e.getLastRow() === 1) seedEntries_();
}

const SAMPLE_PRODUCTS = [
  ['sample-p1', 'Instant noodles', 'product', 'Food', 'carton', 12000, 14500, 4, 5],
  ['sample-p2', 'Spaghetti 500g', 'product', 'Food', 'carton', 15500, 18000, 12, 4],
  ['sample-p3', 'Detergent 500g', 'product', 'Household', 'pack', 1100, 1400, 6, 10],
  ['sample-p4', 'Tinned milk', 'product', 'Food', 'carton', 28000, 32000, 3, 2],
  ['sample-p5', 'Sugar 1kg', 'product', 'Food', 'bag', 1500, 1800, 40, 15],
  ['sample-p6', 'Bottled water 75cl', 'product', 'Drinks', 'pack', 2200, 2800, 0, 6],
  ['sample-p7', 'Vegetable oil 3L', 'product', 'Food', 'bottle', 9500, 11000, 9, 4],
  ['sample-p8', 'Bar soap', 'product', 'Household', 'pack', 3200, 3900, 15, 5],
  ['sample-s1', 'Home delivery', 'service', 'Services', 'trip', 500, 1500, '', '']
];
function seedProducts_() {
  sheet_('Products').getRange(2, 1, SAMPLE_PRODUCTS.length, NP).setValues(SAMPLE_PRODUCTS.map(r => r.concat([true])));
}
function seedEntries_() {
  const P = {}; SAMPLE_PRODUCTS.forEach(r => P[r[0]] = r);
  const now = new Date().toISOString();
  const sale = (d, pid, q, who, method) => { const r = P[pid]; return ['', daysAgo_(d), 'sale', r[2] === 'service' ? 'Services' : 'Sales', r[6] * q, method || 'POS', '', who, now, pid, r[1], q, r[5]]; };
  const exp = (d, cat, amt, note, who, method) => ['', daysAgo_(d), 'expense', cat, amt, method || 'Cash', note, who, now, '', '', '', ''];
  const stk = (d, pid, q, who) => { const r = P[pid]; return ['', daysAgo_(d), 'stock', 'Stock purchase', r[5] * q, 'Bank transfer', '', who, now, pid, r[1], q, r[5]]; };
  const rows = [
    sale(0, 'sample-p1', 3, 'Chidi'), sale(0, 'sample-p3', 8, 'Amaka', 'Cash'), sale(0, 'sample-p5', 10, 'Chidi', 'Cash'),
    sale(0, 'sample-p7', 2, 'Amaka'), sale(0, 'sample-s1', 2, 'Chidi', 'Cash'), sale(0, 'sample-p2', 2, 'Amaka'),
    sale(0, 'sample-p8', 4, 'Chidi', 'Cash'), sale(0, 'sample-p4', 1, 'Owner', 'Bank transfer'),
    exp(0, 'Fuel and generator', 12000, 'Petrol for the generator', 'Chidi'), exp(0, 'Transport and delivery', 2500, 'Keke to the market', 'Amaka'),
    stk(0, 'sample-p2', 6, 'Owner'),
    sale(1, 'sample-p1', 4, 'Chidi'), sale(1, 'sample-p4', 1, 'Owner', 'Bank transfer'), sale(1, 'sample-p6', 6, 'Amaka', 'Cash'),
    sale(1, 'sample-p8', 3, 'Chidi', 'Cash'), exp(1, 'Salaries and wages', 60000, 'Weekly pay for 2 sales assistants', 'Owner', 'Bank transfer'),
    sale(2, 'sample-p2', 3, 'Amaka'), sale(2, 'sample-p5', 12, 'Chidi', 'Cash'), exp(2, 'Electricity and utilities', 15000, 'Prepaid meter token', 'Chidi', 'Mobile money'),
    sale(3, 'sample-p1', 2, 'Amaka'), sale(3, 'sample-p7', 3, 'Chidi'), stk(3, 'sample-p1', 6, 'Owner'),
    sale(4, 'sample-p3', 10, 'Chidi', 'Cash'), sale(4, 'sample-p8', 4, 'Amaka'), exp(4, 'Data and airtime', 8000, 'Shop data bundle', 'Amaka', 'Mobile money'),
    sale(5, 'sample-p1', 3, 'Chidi'), sale(5, 'sample-p5', 8, 'Amaka', 'Cash'), exp(5, 'Repairs', 12500, 'Fixed the shop door lock', 'Owner'),
    sale(6, 'sample-p4', 2, 'Owner', 'Bank transfer'), sale(6, 'sample-p2', 2, 'Chidi'), exp(6, 'Rent', 150000, 'Monthly shop rent', 'Owner', 'Bank transfer')
  ].map((r, i) => { r[0] = 'sample-' + (i + 1); return r; });
  sheet_('Entries').getRange(2, 1, rows.length, NE).setValues(rows);
}

function scheduleSummary_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendDailySummary').forEach(t => ScriptApp.deleteTrigger(t));
  const hour = Math.min(23, Math.max(0, parseInt(settings_()['close time (hour, 0-23)'], 10) || 20));
  ScriptApp.newTrigger('sendDailySummary').timeBased().atHour(hour).everyDays(1).inTimezone(TZ).create();
}

/* ---------- reading ---------- */
function settings_() {
  const out = {};
  sheet_('Settings').getDataRange().getValues().slice(1).forEach(r => { if (r[0]) out[String(r[0]).trim().toLowerCase()] = r[1]; });
  return out;
}
function setSetting_(label, value) {
  const sh = sheet_('Settings'), vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) if (String(vals[i][0]).trim().toLowerCase() === label.toLowerCase()) { sh.getRange(i + 1, 2).setValue(value); return; }
  sh.appendRow([label, value]);
}
function staffByPin_(pin) {
  pin = String(pin || '').trim();
  if (!pin) return null;
  const row = sheet_('Staff').getDataRange().getValues().slice(1).find(r => String(r[1]).trim() === pin && r[0]);
  return row ? { name: String(row[0]), role: String(row[2] || '').toLowerCase() === 'owner' ? 'owner' : 'staff' } : null;
}
function cellDate_(v) { return v instanceof Date ? dayStr_(v) : String(v); }
function entries_() {
  const sh = sheet_('Entries'), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, NE).getValues().filter(r => r[0]).map(r => ({
    id: String(r[0]), date: cellDate_(r[1]), type: TYPES.indexOf(String(r[2])) >= 0 ? String(r[2]) : 'income',
    category: String(r[3]), amount: num_(r[4]), method: String(r[5]), note: String(r[6]), by: String(r[7]),
    createdAt: r[8] instanceof Date ? r[8].toISOString() : String(r[8]),
    itemId: String(r[9] || ''), item: String(r[10] || ''), qty: num_(r[11]), unitCost: r[12] === '' ? null : num_(r[12])
  }));
}
function products_() {
  const sh = sheet_('Products'), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, NP).getValues().map((r, i) => ({ r, row: i + 2 })).filter(o => o.r[0] && o.r[1]).map(({ r, row }) => ({
    row, id: String(r[0]), name: String(r[1]), kind: String(r[2]) === 'service' ? 'service' : 'product',
    category: String(r[3] || ''), unit: String(r[4] || ''), cost: r[5] === '' ? null : num_(r[5]), price: num_(r[6]),
    stock: r[7] === '' ? null : num_(r[7]), reorder: r[8] === '' ? null : num_(r[8]), active: r[9] !== false && String(r[9]).toLowerCase() !== 'false'
  }));
}
function productRow_(id) { return products_().find(p => p.id === String(id)) || null; }

/* ---------- maths shared by the app and the email ---------- */
function totals_(list) {
  const t = { sales: 0, cogs: 0, uncosted: 0, expenses: 0, stockSpend: 0, adjust: 0, cashIn: 0, cashOut: 0 };
  list.forEach(e => {
    if (e.type === 'sale' || e.type === 'income') {
      t.sales += e.amount; t.cashIn += e.amount;
      if (e.type === 'sale') { if (e.unitCost == null) t.uncosted += e.amount; else t.cogs += e.unitCost * e.qty; }
    } else if (e.type === 'expense') { t.expenses += e.amount; t.cashOut += e.amount; }
    else if (e.type === 'stock') { t.stockSpend += e.amount; t.cashOut += e.amount; }
    else if (e.type === 'adjust') t.adjust += e.amount;
  });
  t.gross = t.sales - t.cogs;
  t.net = t.gross - t.expenses + t.adjust;
  return t;
}
function lowStock_(products, entries) {
  const since = daysAgo_(13), sold = {};
  entries.forEach(e => { if (e.type === 'sale' && e.itemId && e.date >= since) sold[e.itemId] = (sold[e.itemId] || 0) + e.qty; });
  return products.filter(p => p.active && p.kind === 'product' && p.stock != null).map(p => {
    const perDay = (sold[p.id] || 0) / 14;
    const daysLeft = perDay > 0 ? p.stock / perDay : null;
    const low = p.stock <= 0 || (p.reorder != null && p.stock <= p.reorder) || (daysLeft != null && daysLeft <= 3);
    const target = Math.max(Math.ceil(perDay * 14), (p.reorder || 0) * 2);
    const order = Math.max(0, target - p.stock);
    return { id: p.id, name: p.name, unit: p.unit, stock: p.stock, reorder: p.reorder, perDay: Math.round(perDay * 10) / 10, daysLeft: daysLeft == null ? null : Math.floor(daysLeft), order: order, orderCost: p.cost == null ? null : order * p.cost, low: low };
  }).filter(x => x.low).sort((a, b) => a.stock - b.stock);
}

/* ---------- stock changes ---------- */
function moveStock_(itemId, delta, newUnitCost) {
  const p = productRow_(itemId);
  if (!p || p.kind !== 'product') return;
  const sh = sheet_('Products'), stock = p.stock == null ? 0 : p.stock;
  if (newUnitCost != null && delta > 0) {
    const avg = stock > 0 && p.cost != null ? (stock * p.cost + delta * newUnitCost) / (stock + delta) : newUnitCost;
    sh.getRange(p.row, 6).setValue(Math.round(avg * 100) / 100);
  }
  sh.getRange(p.row, 8).setValue(stock + delta);
}

/* ---------- web app ---------- */
function doGet() { return json_({ ok: true, version: BACKEND_VERSION, business: settings_()['business name'] || 'Daily books' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const me = staffByPin_(req.pin);
    if (!me) return json_({ ok: false, error: 'pin' });
    lock.waitLock(15000);
    if (!sheet_('Products') || sheet_('Entries').getLastColumn() < NE) ensureSchema_(false);
    const owner = me.role === 'owner', a = req.action;

    if (a === 'list') {
      const s = settings_(), all = entries_(), prods = products_();
      const strip = x => { if (owner) return x; const c = Object.assign({}, x); delete c.unitCost; return c; };
      return json_({
        ok: true, me, today: today_(), version: BACKEND_VERSION,
        settings: { name: s['business name'] || 'Daily books', ownerEmail: owner ? (s['owner email'] || '') : '', closeHour: s['close time (hour, 0-23)'] || 20 },
        entries: all.sort((x, y) => (y.date + y.createdAt).localeCompare(x.date + x.createdAt)).slice(0, 3000).map(strip),
        products: prods.map(p => { const c = Object.assign({}, p); delete c.row; if (!owner) delete c.cost; return c; }),
        low: lowStock_(prods, all).map(x => { if (!owner) delete x.orderCost; return x; })
      });
    }

    if (a === 'add') {
      const x = req.entry || {}, type = TYPES.indexOf(x.type) >= 0 ? x.type : 'income';
      if (type === 'adjust' && !owner) return json_({ ok: false, error: 'forbidden' });
      const date = /^\d{4}-\d{2}-\d{2}$/.test(x.date) ? x.date : today_();
      let amount = num_(x.amount), qty = num_(x.qty), item = '', itemId = '', unitCost = '', cat = clean_(x.category);
      if (type === 'sale' || type === 'stock' || type === 'adjust') {
        const p = productRow_(x.itemId);
        if (!p) return json_({ ok: false, error: 'item' });
        if (type !== 'adjust' && !(qty > 0)) return json_({ ok: false, error: 'qty' });
        itemId = p.id; item = p.name;
        if (type === 'sale') { unitCost = p.cost == null ? '' : p.cost; cat = p.kind === 'service' ? 'Services' : 'Sales'; }
        if (type === 'stock') { const uc = num_(x.unitCost); if (!(uc > 0)) return json_({ ok: false, error: 'cost' }); unitCost = uc; amount = uc * qty; cat = 'Stock purchase'; }
        if (type === 'adjust') { qty = Math.round(num_(x.counted)) - (p.stock || 0); unitCost = p.cost == null ? 0 : p.cost; amount = qty * unitCost; cat = 'Stock count'; if (qty === 0) return json_({ ok: true, id: null, nochange: true }); }
      }
      if (type !== 'adjust' && (!(amount > 0) || amount > 1e12)) return json_({ ok: false, error: 'amount' });
      const id = Utilities.getUuid();
      sheet_('Entries').appendRow([id, date, type, cat, amount, clean_(x.method), clean_(x.note), me.name, new Date().toISOString(), itemId, item, qty || '', unitCost]);
      if (type === 'sale') moveStock_(itemId, -qty, null);
      if (type === 'stock') moveStock_(itemId, qty, unitCost);
      if (type === 'adjust') moveStock_(itemId, qty, null);
      return json_({ ok: true, id });
    }

    if (a === 'delete') {
      const sh = sheet_('Entries'), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(req.id)) {
        const row = sh.getRange(i + 1, 1, 1, NE).getValues()[0];
        if (!owner && String(row[7]) !== me.name) return json_({ ok: false, error: 'forbidden' });
        const t = String(row[2]), q = num_(row[11]);
        if (row[9] && q) { if (t === 'sale') moveStock_(row[9], q, null); if (t === 'stock' || t === 'adjust') moveStock_(row[9], -q, null); }
        sh.deleteRow(i + 1);
        return json_({ ok: true, restore: row.map(v => v instanceof Date ? cellDate_(v) : v) });
      }
      return json_({ ok: true });
    }

    if (a === 'restore') {
      const r = req.row;
      if (!Array.isArray(r) || r.length < 9 || r.length > NE) return json_({ ok: false, error: 'row' });
      if (!owner && String(r[7]) !== me.name) return json_({ ok: false, error: 'forbidden' });
      while (r.length < NE) r.push('');
      sheet_('Entries').appendRow(r.map((v, i) => (i === 2 || i === 4 || i >= 9) ? v : clean_(v)));
      const t = String(r[2]), q = num_(r[11]);
      if (r[9] && q) { if (t === 'sale') moveStock_(r[9], -q, null); if (t === 'stock' || t === 'adjust') moveStock_(r[9], q, null); }
      return json_({ ok: true });
    }

    if (!owner) return json_({ ok: false, error: 'forbidden' });

    if (a === 'saveProduct') {
      const x = req.product || {};
      const name = clean_(x.name, 80).trim();
      if (!name) return json_({ ok: false, error: 'name' });
      const kind = x.kind === 'service' ? 'service' : 'product';
      const val = v => (v === '' || v == null) ? '' : num_(v);
      const ex = x.id ? productRow_(x.id) : null;
      const row = [ex ? ex.id : Utilities.getUuid(), name, kind, clean_(x.category, 40), clean_(x.unit, 20), val(x.cost), num_(x.price),
        kind === 'service' ? '' : (ex && ex.kind === 'product' ? (ex.stock == null ? '' : ex.stock) : val(x.stock)),
        kind === 'service' ? '' : val(x.reorder), x.active !== false];
      if (ex) sheet_('Products').getRange(ex.row, 1, 1, NP).setValues([row]); else sheet_('Products').appendRow(row);
      return json_({ ok: true, id: row[0] });
    }

    if (a === 'importProducts') {
      const lines = String(req.text || '').split(/\r?\n/).map(l => l.split(/\t|,/).map(c => c.trim())).filter(c => c[0]);
      const existing = {}; products_().forEach(p => existing[p.name.toLowerCase()] = p);
      const n = v => (v === undefined || v === '') ? '' : num_(String(v).replace(/[^\d.\-]/g, ''));
      let added = 0, updated = 0;
      lines.forEach(c => {
        if (c[1] && /[a-z]/i.test(c[1])) return; // header row
        const [name, cost, price, stock, reorder, unit, category] = c;
        const ex = existing[name.toLowerCase()];
        const row = [ex ? ex.id : Utilities.getUuid(), clean_(name, 80), 'product', clean_(category || (ex && ex.category) || '', 40), clean_(unit || (ex && ex.unit) || '', 20), n(cost), n(price), n(stock), n(reorder), true];
        if (ex) { sheet_('Products').getRange(ex.row, 1, 1, NP).setValues([row]); updated++; }
        else { sheet_('Products').appendRow(row); existing[name.toLowerCase()] = { id: row[0] }; added++; }
      });
      return json_({ ok: true, added, updated });
    }

    if (a === 'settings') {
      const v = req.settings || {};
      if (v.name) setSetting_('Business name', clean_(v.name, 60));
      if (typeof v.ownerEmail === 'string') setSetting_('Owner email', v.ownerEmail.slice(0, 120));
      if (v.closeHour !== undefined) { setSetting_('Close time (hour, 0-23)', Math.min(23, Math.max(0, parseInt(v.closeHour, 10) || 20))); scheduleSummary_(); }
      return json_({ ok: true });
    }

    if (a === 'clearSample') {
      ['Entries', 'Products'].forEach(nm => {
        const sh = sheet_(nm); if (sh.getLastRow() < 2) return;
        const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
        for (let i = ids.length - 1; i >= 1; i--) if (String(ids[i][0]).indexOf('sample-') === 0) sh.deleteRow(i + 1);
      });
      return json_({ ok: true });
    }

    if (a === 'sendNow') { const sent = sendDailySummary(); return json_({ ok: true, sent: !!sent }); }

    return json_({ ok: false, error: 'action' });
  } catch (err) {
    return json_({ ok: false, error: 'server', detail: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- daily summary email ---------- */
function sendDailySummary() {
  const s = settings_(), to = String(s['owner email'] || '').trim();
  if (!to) return false;
  const t = today_(), all = entries_(), prods = products_();
  const day = all.filter(x => x.date === t), yday = all.filter(x => x.date === daysAgo_(1));
  const T = totals_(day), Y = totals_(yday), low = lowStock_(prods, all);
  const name = s['business name'] || 'Daily books';
  const dateText = Utilities.formatDate(new Date(), TZ, 'EEEE d MMMM yyyy');

  const sold = {}; day.filter(x => x.type === 'sale').forEach(x => { sold[x.item] = sold[x.item] || { q: 0, v: 0 }; sold[x.item].q += x.qty; sold[x.item].v += x.amount; });
  const top = Object.entries(sold).sort((a, b) => b[1].v - a[1].v).slice(0, 5);
  const cats = {}; day.filter(x => x.type === 'expense').forEach(x => cats[x.category] = (cats[x.category] || 0) + x.amount);
  const expCats = Object.entries(cats).sort((a, b) => b[1] - a[1]);
  const byWho = {}; day.forEach(x => byWho[x.by] = (byWho[x.by] || 0) + 1);

  const lines = [
    `Sales: ${naira_(T.sales)}`,
    `Cost of items sold: ${naira_(T.cogs)}`,
    `Gross profit: ${naira_(T.gross)}`,
    `Running costs: ${naira_(T.expenses)}`,
    `Net profit: ${naira_(T.net)}` + (yday.length ? ` (yesterday ${naira_(Y.net)})` : ''),
    `Cash in ${naira_(T.cashIn)}, cash out ${naira_(T.cashOut)}` + (T.stockSpend ? ` (incl. ${naira_(T.stockSpend)} on new stock)` : '')
  ];
  if (T.adjust) lines.push(`Stock count difference: ${naira_(T.adjust)}`);
  if (T.uncosted) lines.push(`Note: ${naira_(T.uncosted)} of sales were items with no cost price, so profit is overstated by up to that amount.`);
  if (top.length) lines.push('Best sellers: ' + top.map(([n, v]) => `${n} x${v.q} (${naira_(v.v)})`).join(', '));
  if (expCats.length) lines.push('Running costs: ' + expCats.map(([c, v]) => `${c} ${naira_(v)}`).join(', '));
  lines.push(day.length ? 'Recorded by: ' + Object.entries(byWho).map(([n, c]) => `${n} (${c})`).join(', ') : 'No entries were recorded today.');
  const lowLines = low.map(x => `${x.name}: ${x.stock <= 0 ? 'out of stock' : x.stock + ' ' + (x.unit || '') + ' left'}` + (x.reorder != null ? `, reorder at ${x.reorder}` : '') + (x.daysLeft != null && x.stock > 0 ? `, about ${x.daysLeft} day(s) left` : '') + (x.order ? `. Suggest ordering ${x.order}` + (x.orderCost != null ? ` (${naira_(x.orderCost)})` : '') : ''));
  const restock = low.reduce((a, x) => a + (x.orderCost || 0), 0);

  let comment = '';
  const key = PropertiesService.getScriptProperties().getProperty('CLAUDE_API_KEY');
  if (key && day.length) {
    try {
      const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
        payload: JSON.stringify({
          model: 'claude-haiku-5-5', max_tokens: 300,
          system: 'You write a two or three sentence end-of-day note for a small Nigerian business owner. Plain, friendly English. Mention the most useful thing: a big change versus yesterday, a large cost, or stock that will run out soon. No greetings, no sign-off, no lists, no dashes as punctuation.',
          messages: [{ role: 'user', content: `${name}, ${dateText}\n${lines.join('\n')}\nRunning low:\n${lowLines.join('\n') || 'nothing'}` }]
        })
      });
      const body = JSON.parse(res.getContentText());
      comment = (body.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
    } catch (err) { comment = ''; }
  }

  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const cell = (label, value, color, bg) => `<td style="padding:12px 14px;${bg ? 'background:' + bg + ';color:#fff;' : ''}"><div style="font-size:12px;${bg ? '' : 'color:#56637f'}">${label}</div><div style="font-size:19px;font-weight:bold;${color ? 'color:' + color : ''}">${value}</div></td>`;
  const lowTable = low.length ? `<h3 style="margin:18px 0 6px;font-size:16px">Running low (${low.length})</h3>
    <table style="width:100%;border-collapse:collapse;font-size:14px"><tr style="color:#56637f;text-align:left"><th style="padding:6px 4px">Item</th><th style="padding:6px 4px">Left</th><th style="padding:6px 4px">Days left</th><th style="padding:6px 4px">Order</th></tr>
    ${low.map(x => `<tr style="border-top:1px solid #dde3ef"><td style="padding:6px 4px">${esc(x.name)}</td><td style="padding:6px 4px;color:${x.stock <= 0 ? '#e0115f' : '#0b1f4b'};font-weight:bold">${x.stock <= 0 ? 'Out' : x.stock + ' ' + esc(x.unit || '')}</td><td style="padding:6px 4px">${x.daysLeft == null || x.stock <= 0 ? '-' : x.daysLeft}</td><td style="padding:6px 4px">${x.order ? x.order + (x.orderCost != null ? ' (' + naira_(x.orderCost) + ')' : '') : '-'}</td></tr>`).join('')}</table>
    ${restock ? `<div style="margin-top:6px;color:#56637f">Estimated restock cost: <b style="color:#0b1f4b">${naira_(restock)}</b></div>` : ''}` : '<p style="color:#56637f;margin:14px 0 0">No items are running low.</p>';
  const html = `<div style="font-family:Arial,sans-serif;max-width:600px;color:#0b1f4b">
    <div style="background:#0b1f4b;color:#fff;padding:16px 20px;border-radius:12px 12px 0 0"><div style="font-size:13px;opacity:.8">${esc(dateText)}</div><div style="font-size:22px;font-weight:bold">${esc(name)}: close of day</div></div>
    <table style="width:100%;border-collapse:collapse;border:1px solid #dde3ef;border-top:0"><tr>${cell('Sales', naira_(T.sales), '#1d4ed8')}${cell('Gross profit', naira_(T.gross))}${cell('Running costs', naira_(T.expenses), '#e0115f')}${cell('Net profit', naira_(T.net), '', '#e0115f')}</tr></table>
    <div style="padding:16px 20px;border:1px solid #dde3ef;border-top:0;border-radius:0 0 12px 12px;font-size:15px;line-height:1.6">
      ${comment ? `<p style="margin:0 0 12px">${esc(comment)}</p>` : ''}
      ${lines.slice(5).map(l => `<div>${esc(l)}</div>`).join('')}
      ${yday.length ? `<div style="color:#56637f;margin-top:6px">Yesterday's net profit: ${naira_(Y.net)}</div>` : ''}
      ${lowTable}
    </div></div>`;
  const plain = `${name}: ${dateText}\n\n` + (comment ? comment + '\n\n' : '') + lines.join('\n') + '\n\nRunning low:\n' + (lowLines.join('\n') || 'Nothing') + (restock ? `\nEstimated restock cost: ${naira_(restock)}` : '');
  MailApp.sendEmail({ to: to, subject: `${name}: ${naira_(T.net)} net profit` + (low.length ? `, ${low.length} item${low.length > 1 ? 's' : ''} running low` : '') + ` (${Utilities.formatDate(new Date(), TZ, 'd MMM')})`, body: plain, htmlBody: html });
  return true;
}
