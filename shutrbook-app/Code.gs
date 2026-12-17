/**
 * Shutrbook back end 2.3.0: Google Sheets back end with products, stock, real profit, receipts, invoices and offline uploads.
 *
 * FIRST TIME
 * 1. Paste this whole file into Extensions > Apps Script (replace what is there).
 * 2. Pick "setup" in the function menu and click Run. Allow the permissions.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 4. Copy the Web app URL and paste it into the Shutrbook app.
 *
 * UPDATING FROM v1
 * Paste this file over the old one, save, run "setup" once, then
 * Deploy > Manage deployments > pencil > Version: New version > Deploy.
 * Your existing entries are kept; a Products tab is added.
 *
 * Optional: Project Settings > Script properties > CLAUDE_API_KEY adds a short
 * note from Claude to the daily email.
 */

const BACKEND_VERSION = '2.3.0';
const TZ = 'Africa/Lagos';
const ENTRY_HEADERS = ['ID', 'Date', 'Type', 'Category', 'Amount', 'Paid by', 'Note', 'Recorded by', 'Created at', 'Item ID', 'Item', 'Qty', 'Unit cost'];
const PRODUCT_HEADERS = ['ID', 'Name', 'Kind', 'Category', 'Unit', 'Cost price', 'Selling price', 'Stock', 'Reorder level', 'Active'];
const CLIENT_HEADERS = ['ID', 'Name', 'Email', 'Phone', 'Created at'];
const DOC_HEADERS = ['ID', 'Number', 'Kind', 'Client ID', 'Client name', 'Email', 'Phone', 'Items', 'Subtotal', 'Discount', 'VAT', 'Total', 'Paid', 'Status', 'Date', 'Due date', 'Note', 'Created by', 'Token', 'Created at', 'Method'];
const NE = ENTRY_HEADERS.length, NP = PRODUCT_HEADERS.length, NC = CLIENT_HEADERS.length, ND = DOC_HEADERS.length;
const VAT_RATE = 0.075;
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
  if (!sheet_('Clients')) { const c = ss.insertSheet('Clients'); c.appendRow(CLIENT_HEADERS); c.setFrozenRows(1); c.getRange('D:D').setNumberFormat('@'); }
  let d = sheet_('Documents'); const newDocs = !d;
  if (!d) { d = ss.insertSheet('Documents'); d.appendRow(DOC_HEADERS); d.setFrozenRows(1); d.getRange('G:G').setNumberFormat('@'); }
  let p = sheet_('Products');
  const newProducts = !p;
  if (!p) { p = ss.insertSheet('Products'); p.appendRow(PRODUCT_HEADERS); p.setFrozenRows(1); }
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (seed && newProducts && p.getLastRow() === 1) seedProducts_();
  if (seed && e.getLastRow() === 1) seedEntries_();
  if (seed && newDocs && d.getLastRow() === 1) seedDocs_();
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
  ['sample-s1', 'Home delivery', 'service', 'Services', 'trip', 500, 1500, '', ''],
  ['sample-s2', 'Consultation (1 hour)', 'service', 'Services', 'hour', '', 15000, '', ''],
  ['sample-s3', 'Installation', 'service', 'Services', 'job', 2000, 12000, '', '']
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

function seedDocs_() {
  const now = new Date().toISOString();
  const cl = [['sample-c1', 'Ada Okafor', 'ada@example.com', '08030000001', now], ['sample-c2', 'Bayo Stores', 'accounts@example.com', '08030000002', now], ['sample-c3', 'Chika Eze', '', '08030000003', now]];
  sheet_('Clients').getRange(2, 1, cl.length, NC).setValues(cl);
  const it = (n, q, p) => ({ name: n, qty: q, price: p });
  const docs = [
    ['sample-d1', 'INV-0001', 'invoice', 'sample-c2', 'Bayo Stores', 'accounts@example.com', '08030000002', JSON.stringify([it('Installation', 2, 12000), it('Consultation (1 hour)', 1, 15000)]), 39000, 0, 0, 39000, 0, 'unpaid', daysAgo_(12), daysAgo_(5), '', 'Owner', Utilities.getUuid().replace(/-/g, ''), now, ''],
    ['sample-d2', 'INV-0002', 'invoice', 'sample-c1', 'Ada Okafor', 'ada@example.com', '08030000001', JSON.stringify([it('Consultation (1 hour)', 3, 15000)]), 45000, 0, 0, 45000, 20000, 'part', daysAgo_(3), daysAgo_(-4), '', 'Owner', Utilities.getUuid().replace(/-/g, ''), now, ''],
    ['sample-d3', 'RCT-0001', 'receipt', 'sample-c3', 'Chika Eze', '', '08030000003', JSON.stringify([it('Home delivery', 2, 1500)]), 3000, 0, 0, 3000, 3000, 'paid', daysAgo_(0), '', '', 'Chidi', Utilities.getUuid().replace(/-/g, ''), now, 'Cash']
  ];
  sheet_('Documents').getRange(2, 1, docs.length, ND).setValues(docs);
  setSetting_('Invoice counter', 2); setSetting_('Receipt counter', 1);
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
function profile_(s, full) {
  s = s || settings_();
  const p = {
    type: ['products', 'services', 'both'].indexOf(String(s['business type'] || '')) >= 0 ? String(s['business type']) : '',
    name: s['business name'] || 'Shutrbook', address: String(s['business address'] || ''), phone: String(s['business phone'] || ''),
    email: String(s['business email'] || ''), bankName: String(s['bank name'] || ''), accountNumber: String(s['account number'] || ''),
    accountName: String(s['account name'] || ''), footer: String(s['receipt note'] || ''), vat: String(s['vat (7.5%)'] || '').toLowerCase() === 'on'
  };
  if (full !== false) p.logo = /^data:image\/(png|jpeg|webp);base64,/.test(String(s['logo'] || '')) ? String(s['logo']) : '';
  return p;
}
function clients_() {
  const sh = sheet_('Clients'); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, NC).getValues().map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]), email: String(r[2]), phone: String(r[3]) })).filter(c => c.id);
}
function docs_() {
  const sh = sheet_('Documents'); if (!sh || sh.getLastRow() < 2) return [];
  const t = today_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, ND).getValues().map((r, i) => {
    let items = []; try { items = JSON.parse(r[7] || '[]'); } catch (e) {}
    const d = { row: i + 2, id: String(r[0]), number: String(r[1]), kind: String(r[2]) === 'invoice' ? 'invoice' : 'receipt', clientId: String(r[3]), client: String(r[4]), email: String(r[5]), phone: String(r[6]),
      items, subtotal: num_(r[8]), discount: num_(r[9]), vat: num_(r[10]), total: num_(r[11]), paid: num_(r[12]), status: String(r[13]), date: cellDate_(r[14]), due: r[15] ? cellDate_(r[15]) : '',
      note: String(r[16]), by: String(r[17]), token: String(r[18]), createdAt: r[19] instanceof Date ? r[19].toISOString() : String(r[19]), method: String(r[20] || '') };
    if (d.status !== 'void') d.status = d.paid >= d.total - 0.5 ? 'paid' : d.kind === 'invoice' && d.due && d.due < t ? 'overdue' : d.paid > 0 ? 'part' : 'unpaid';
    return d;
  }).filter(d => d.id);
}
function upsertClient_(c) {
  const name = clean_(c.name, 80).trim(), email = String(c.email || '').trim().toLowerCase().slice(0, 120), phone = String(c.phone || '').replace(/[^\d+]/g, '').slice(0, 20);
  const list = clients_(), digits = phone.replace(/\D/g, '').slice(-10);
  let ex = (email && list.find(x => x.email.toLowerCase() === email)) || (digits && list.find(x => x.phone.replace(/\D/g, '').slice(-10) === digits)) || list.find(x => x.name.toLowerCase() === name.toLowerCase());
  if (ex) {
    const sh = sheet_('Clients');
    if (email && !ex.email) sh.getRange(ex.row, 3).setValue(email);
    if (phone && !ex.phone) sh.getRange(ex.row, 4).setValue(phone);
    return { id: ex.id, name: ex.name, email: email || ex.email, phone: phone || ex.phone };
  }
  const id = Utilities.getUuid();
  sheet_('Clients').appendRow([id, name, email, phone, new Date().toISOString()]);
  return { id, name, email, phone };
}
function nextNumber_(kind) {
  const label = kind === 'invoice' ? 'Invoice counter' : 'Receipt counter';
  const n = (parseInt(settings_()[label.toLowerCase()], 10) || 0) + 1;
  setSetting_(label, n);
  return (kind === 'invoice' ? 'INV-' : 'RCT-') + String(n).padStart(4, '0');
}
function publicDoc_(d) { const c = Object.assign({}, d); delete c.row; return c; }
function addEntryRow_(type, cat, amount, method, note, by, itemId, item, qty, unitCost, date) {
  const id = Utilities.getUuid();
  sheet_('Entries').appendRow([id, date || today_(), type, cat, amount, clean_(method), clean_(note), by, new Date().toISOString(), itemId || '', item || '', qty || '', unitCost == null ? '' : unitCost]);
  return id;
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
function doGet(e) {
  const t = e && e.parameter && String(e.parameter.doc || '');
  if (t) {
    if (!/^[a-f0-9]{32,40}$/.test(t)) return json_({ ok: false, error: 'doc' });
    const d = docs_().find(z => z.token === t);
    if (!d || d.status === 'void') return json_({ ok: false, error: 'doc' });
    const c = publicDoc_(d); delete c.clientId; delete c.by;
    return json_({ ok: true, doc: c, profile: profile_() });
  }
  return json_({ ok: true, version: BACKEND_VERSION, business: settings_()['business name'] || 'Shutrbook' });
}

/* ---------- receipt and invoice layout (email and PDF) ---------- */
function docHtml_(d, p) {
  const esc = v => String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const inv = d.kind === 'invoice', title = inv ? 'INVOICE' : 'RECEIPT';
  const fd = v => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v || ''); return m ? Utilities.formatDate(new Date(+m[1], +m[2] - 1, +m[3], 12), TZ, 'd MMM yyyy') : esc(v); };
  const head = p.logo ? `<img src="${p.logo}" alt="" style="max-height:64px;max-width:180px">` : `<div style="font-size:22px;font-weight:bold">${esc(p.name)}</div>`;
  const rows = d.items.map(i => `<tr><td style="padding:8px 0;border-bottom:1px solid #e3e8f2">${esc(i.name)}</td><td style="padding:8px 0;border-bottom:1px solid #e3e8f2;text-align:center">${esc(i.qty)}</td><td style="padding:8px 0;border-bottom:1px solid #e3e8f2;text-align:right">${naira_(i.price)}</td><td style="padding:8px 0;border-bottom:1px solid #e3e8f2;text-align:right">${naira_(i.qty * i.price)}</td></tr>`).join('');
  const line = (l, v, b) => `<tr><td style="padding:4px 0;color:#5a6683">${l}</td><td style="padding:4px 0;text-align:right;${b ? 'font-weight:bold;font-size:18px' : ''}">${v}</td></tr>`;
  const bal = d.total - d.paid;
  const bank = inv && p.accountNumber && bal > 0 ? `<div style="margin-top:18px;padding:12px 14px;background:#f5f7fc;border-radius:8px;font-size:14px"><b>Pay by transfer</b><br>${esc(p.bankName)} · ${esc(p.accountNumber)}<br>${esc(p.accountName)}</div>` : '';
  return `<div style="font-family:Arial,Helvetica,sans-serif;color:#0b1f4b;max-width:620px;margin:0 auto;padding:24px">
  <table style="width:100%;border-collapse:collapse"><tr><td style="vertical-align:top">${head}<div style="font-size:13px;color:#5a6683;margin-top:6px">${p.logo ? '<b style="color:#0b1f4b">' + esc(p.name) + '</b>' : ''}${p.address ? '<br>' + esc(p.address) : ''}${p.phone ? '<br>' + esc(p.phone) : ''}${p.email ? '<br>' + esc(p.email) : ''}</div></td>
  <td style="vertical-align:top;text-align:right"><div style="font-size:24px;font-weight:bold;color:#e0115f">${title}</div><div style="font-size:14px">${esc(d.number)}</div><div style="font-size:13px;color:#5a6683">${fd(d.date)}${inv && d.due ? '<br>Due ' + fd(d.due) : ''}</div>${d.status === 'paid' ? '<div style="display:inline-block;margin-top:6px;padding:2px 10px;border-radius:999px;background:#e3f4ea;color:#1f6f43;font-size:12px;font-weight:bold">PAID</div>' : ''}</td></tr></table>
  <div style="margin:22px 0 10px;font-size:14px"><span style="color:#5a6683">${inv ? 'Bill to' : 'Received from'}</span><br><b>${esc(d.client)}</b>${d.email ? '<br>' + esc(d.email) : ''}${d.phone ? '<br>' + esc(d.phone) : ''}</div>
  <table style="width:100%;border-collapse:collapse;font-size:14px"><tr style="color:#5a6683;text-align:left"><th style="padding:6px 0;border-bottom:2px solid #0b1f4b">Item</th><th style="padding:6px 0;border-bottom:2px solid #0b1f4b;text-align:center">Qty</th><th style="padding:6px 0;border-bottom:2px solid #0b1f4b;text-align:right">Price</th><th style="padding:6px 0;border-bottom:2px solid #0b1f4b;text-align:right">Amount</th></tr>${rows}</table>
  <table style="width:60%;margin-left:40%;border-collapse:collapse;font-size:14px;margin-top:10px">${line('Subtotal', naira_(d.subtotal))}${d.discount ? line('Discount', '-' + naira_(d.discount)) : ''}${d.vat ? line('VAT (7.5%)', naira_(d.vat)) : ''}${line('Total', naira_(d.total), true)}${inv && d.paid ? line('Paid', naira_(d.paid)) : ''}${inv ? line('Balance due', naira_(bal), true) : line('Paid by', esc(d.method || 'Paid'))}</table>
  ${bank}${d.note ? `<p style="font-size:14px;margin-top:16px">${esc(d.note)}</p>` : ''}
  <p style="font-size:13px;color:#5a6683;margin-top:22px;text-align:center">${esc(p.footer || (inv ? 'Thank you for your business.' : 'Thank you for your patronage.'))}</p></div>`;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const me = staffByPin_(req.pin);
    if (!me) return json_({ ok: false, error: 'pin' });
    lock.waitLock(15000);
    if (!sheet_('Products') || !sheet_('Documents') || sheet_('Entries').getLastColumn() < NE) ensureSchema_(false);
    const owner = me.role === 'owner', a = req.action;

    if (a === 'list') {
      const s = settings_(), all = entries_(), prods = products_();
      const strip = x => { if (owner) return x; const c = Object.assign({}, x); delete c.unitCost; return c; };
      return json_({
        ok: true, me, today: today_(), version: BACKEND_VERSION,
        settings: { name: s['business name'] || 'Shutrbook', ownerEmail: owner ? (s['owner email'] || '') : '', closeHour: s['close time (hour, 0-23)'] || 20 },
        entries: all.sort((x, y) => (y.date + y.createdAt).localeCompare(x.date + x.createdAt)).slice(0, 3000).map(strip),
        products: prods.map(p => { const c = Object.assign({}, p); delete c.row; if (!owner) delete c.cost; return c; }),
        low: lowStock_(prods, all).map(x => { if (!owner) delete x.orderCost; return x; }),
        profile: profile_(s), clients: clients_().map(c => { delete c.row; return c; }),
        documents: docs_().sort((x, y) => (y.date + y.createdAt).localeCompare(x.date + x.createdAt)).slice(0, 1500).map(publicDoc_)
      });
    }

    if (a === 'add') {
      const x = req.entry || {}, type = TYPES.indexOf(x.type) >= 0 ? x.type : 'income';
      if (type === 'adjust' && !owner) return json_({ ok: false, error: 'forbidden' });
      // An entry saved offline carries its own ID from the phone. If it already arrived, don't add it twice.
      const cid = /^[A-Za-z0-9-]{8,64}$/.test(String(x.cid || '')) ? String(x.cid) : '';
      if (cid && sheet_('Entries').getRange('A:A').createTextFinder(cid).matchEntireCell(true).findNext()) return json_({ ok: true, id: cid, dup: true });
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
      const id = cid || Utilities.getUuid();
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

    if (a === 'createDoc') {
      const x = req.doc || {}, kind = x.kind === 'invoice' ? 'invoice' : 'receipt';
      if (!String((x.client || {}).name || '').trim()) return json_({ ok: false, error: 'client' });
      const items = (x.items || []).map(i => {
        const p = i.itemId ? productRow_(i.itemId) : null;
        return { name: clean_(i.name || (p && p.name) || '', 80).trim(), qty: Math.max(0, num_(i.qty) || 1), price: Math.max(0, num_(i.price)), itemId: p ? p.id : '' };
      }).filter(i => i.name && i.qty > 0 && i.price > 0).slice(0, 50);
      if (!items.length) return json_({ ok: false, error: 'items' });
      const prof = profile_(null, false), date = /^\d{4}-\d{2}-\d{2}$/.test(x.date) ? x.date : today_();
      const subtotal = items.reduce((t, i) => t + i.qty * i.price, 0), discount = Math.min(subtotal, Math.max(0, num_(x.discount)));
      const vat = prof.vat && x.vat !== false ? Math.round((subtotal - discount) * VAT_RATE) : 0, total = subtotal - discount + vat;
      const c = upsertClient_(x.client), number = nextNumber_(kind), method = clean_(x.method || '', 30);
      const paid = kind === 'receipt' ? total : 0, due = kind === 'invoice' && /^\d{4}-\d{2}-\d{2}$/.test(x.due) ? x.due : '';
      if (kind === 'receipt' && x.record !== false) {
        const f = subtotal ? (subtotal - discount) / subtotal : 1;
        items.forEach(i => {
          const p = i.itemId ? productRow_(i.itemId) : null, amt = Math.round(i.qty * i.price * f * 100) / 100;
          if (p) { addEntryRow_('sale', p.kind === 'service' ? 'Services' : 'Sales', amt, method, number + ' ' + c.name, me.name, p.id, p.name, i.qty, p.cost == null ? '' : p.cost, date); if (p.kind === 'product') moveStock_(p.id, -i.qty, null); }
          else addEntryRow_('income', 'Services', amt, method, number + ' ' + i.name + ' for ' + c.name, me.name, '', '', '', null, date);
        });
        if (vat) addEntryRow_('income', 'VAT collected', vat, method, number, me.name, '', '', '', null, date);
      }
      const id = Utilities.getUuid(), token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
      sheet_('Documents').appendRow([id, number, kind, c.id, c.name, c.email, c.phone, JSON.stringify(items), subtotal, discount, vat, total, paid, kind === 'receipt' ? 'paid' : 'unpaid', date, due, clean_(x.note || '', 300), me.name, token, new Date().toISOString(), method]);
      return json_({ ok: true, doc: publicDoc_(docs_().find(d => d.id === id)) });
    }

    if (a === 'payDoc') {
      const d = docs_().find(z => z.id === String(req.id));
      if (!d || d.kind !== 'invoice' || d.status === 'void') return json_({ ok: false, error: 'doc' });
      const amount = Math.min(Math.max(0, num_(req.amount)), d.total - d.paid);
      if (!(amount > 0)) return json_({ ok: false, error: 'amount' });
      addEntryRow_('income', 'Invoice payment', amount, req.method || '', d.number + ' ' + d.client, me.name, '', '', '', null, today_());
      sheet_('Documents').getRange(d.row, 13).setValue(d.paid + amount);
      return json_({ ok: true, doc: publicDoc_(docs_().find(z => z.id === d.id)) });
    }

    if (a === 'pdf' || a === 'emailDoc') {
      const d = docs_().find(z => z.id === String(req.id));
      if (!d) return json_({ ok: false, error: 'doc' });
      const prof = profile_(), html = docHtml_(d, prof);
      const blob = Utilities.newBlob(html, 'text/html', d.number + '.html').getAs('application/pdf').setName(d.number + '.pdf');
      if (a === 'pdf') return json_({ ok: true, name: d.number + '.pdf', data: Utilities.base64Encode(blob.getBytes()) });
      const to = String(req.to || d.email || '').trim();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return json_({ ok: false, error: 'email' });
      MailApp.sendEmail({ to: to, name: prof.name, subject: `${d.kind === 'invoice' ? 'Invoice' : 'Receipt'} ${d.number} from ${prof.name}`, htmlBody: html, attachments: [blob], replyTo: prof.email || undefined });
      return json_({ ok: true });
    }

    if (!owner) return json_({ ok: false, error: 'forbidden' });

    if (a === 'voidDoc') {
      const d = docs_().find(z => z.id === String(req.id));
      if (!d) return json_({ ok: false, error: 'doc' });
      sheet_('Documents').getRange(d.row, 14).setValue('void');
      return json_({ ok: true });
    }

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
      if (['products', 'services', 'both'].indexOf(v.type) >= 0) setSetting_('Business type', v.type);
      const txt = { address: 'Business address', phone: 'Business phone', bizEmail: 'Business email', bankName: 'Bank name', accountNumber: 'Account number', accountName: 'Account name', footer: 'Receipt note' };
      Object.keys(txt).forEach(k => { if (typeof v[k] === 'string') setSetting_(txt[k], clean_(v[k], k === 'footer' || k === 'address' ? 200 : 80)); });
      if (typeof v.vat === 'boolean') setSetting_('VAT (7.5%)', v.vat ? 'on' : 'off');
      if (typeof v.logo === 'string') {
        if (v.logo === '' || (/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(v.logo) && v.logo.length < 48000)) setSetting_('Logo', v.logo);
        else return json_({ ok: false, error: 'logo' });
      }
      return json_({ ok: true });
    }

    if (a === 'clearSample') {
      ['Entries', 'Products', 'Documents', 'Clients'].forEach(nm => {
        const sh = sheet_(nm); if (!sh || sh.getLastRow() < 2) return;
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
  const name = s['business name'] || 'Shutrbook';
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
  const open = docs_().filter(d => d.kind === 'invoice' && (d.status === 'unpaid' || d.status === 'part' || d.status === 'overdue'));
  const owed = open.reduce((a, d) => a + d.total - d.paid, 0), overdue = open.filter(d => d.status === 'overdue');
  if (open.length) lines.push(`Money owed to you: ${naira_(owed)} on ${open.length} invoice${open.length > 1 ? 's' : ''}` + (overdue.length ? `, ${overdue.length} overdue: ` + overdue.slice(0, 5).map(d => `${d.client} ${naira_(d.total - d.paid)} (${d.number})`).join(', ') : ''));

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
