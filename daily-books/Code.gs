/**
 * Daily books: Google Sheets back end.
 *
 * 1. Paste this whole file into Extensions > Apps Script (replace what is there).
 * 2. Pick "setup" in the function menu and click Run. Allow the permissions.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 4. Copy the Web app URL and paste it into the Daily books app.
 *
 * PINs, the owner's email and the closing time live in the "Staff" and "Settings" tabs.
 * Optional: Project Settings > Script properties > add CLAUDE_API_KEY to have Claude
 * write a short comment in the daily email.
 */

const TZ = 'Africa/Lagos';
const ENTRY_HEADERS = ['ID', 'Date', 'Type', 'Category', 'Amount', 'Paid by', 'Note', 'Recorded by', 'Created at'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function naira_(n) { return '₦' + Math.round(n || 0).toLocaleString('en-US'); }

/* ---------- one-time setup ---------- */
function setup() {
  const ss = ss_();
  let e = sheet_('Entries');
  if (!e) { e = ss.insertSheet('Entries'); e.appendRow(ENTRY_HEADERS); e.setFrozenRows(1); }
  let s = sheet_('Staff');
  if (!s) {
    s = ss.insertSheet('Staff');
    s.appendRow(['Name', 'PIN', 'Role']);
    s.appendRow(['Owner', '1234', 'owner']);
    s.appendRow(['Chidi', '1111', 'staff']);
    s.appendRow(['Amaka', '2222', 'staff']);
    s.getRange('B:B').setNumberFormat('@');
    s.setFrozenRows(1);
  }
  let st = sheet_('Settings');
  if (!st) {
    st = ss.insertSheet('Settings');
    st.appendRow(['Setting', 'Value']);
    st.appendRow(['Business name', 'Adaeze Stores']);
    st.appendRow(['Owner email', Session.getEffectiveUser().getEmail()]);
    st.appendRow(['Close time (hour, 0-23)', 20]);
    st.setFrozenRows(1);
  }
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0) ss.deleteSheet(first);
  if (e.getLastRow() === 1) seedSample_();
  scheduleSummary_();
  Logger.log('Setup done. Now deploy as a web app.');
}

function seedSample_() {
  const d = n => { const x = new Date(); x.setDate(x.getDate() - n); return Utilities.formatDate(x, TZ, 'yyyy-MM-dd'); };
  const rows = [
    [0, 'income', 'Sales', 184500, 'POS', 'Morning sales', 'Chidi'],
    [0, 'income', 'Sales', 62000, 'Cash', 'Walk-in customers', 'Amaka'],
    [0, 'expense', 'Fuel and generator', 35000, 'Cash', '25 litres of petrol', 'Chidi'],
    [0, 'expense', 'Stock and inventory', 120000, 'Bank transfer', '10 cartons of noodles', 'Owner'],
    [0, 'expense', 'Transport and delivery', 4500, 'Cash', 'Keke to the market', 'Amaka'],
    [1, 'income', 'Sales', 230000, 'POS', 'Friday sales', 'Chidi'],
    [1, 'income', 'Customer deposit', 45000, 'Bank transfer', 'Deposit for a bulk order', 'Owner'],
    [1, 'expense', 'Fuel and generator', 28000, 'Cash', 'Diesel', 'Chidi'],
    [1, 'expense', 'Salaries and wages', 60000, 'Bank transfer', 'Weekly pay for 2 sales assistants', 'Owner'],
    [2, 'income', 'Sales', 198000, 'POS', '', 'Amaka'],
    [2, 'expense', 'Electricity and utilities', 15000, 'Mobile money', 'Prepaid meter token', 'Chidi'],
    [3, 'income', 'Sales', 176500, 'Cash', '', 'Amaka'],
    [3, 'expense', 'Stock and inventory', 95000, 'Bank transfer', 'Detergent and soap restock', 'Owner'],
    [4, 'income', 'Sales', 154000, 'POS', '', 'Chidi'],
    [4, 'expense', 'Data and airtime', 8000, 'Mobile money', 'Shop data bundle', 'Amaka'],
    [5, 'income', 'Sales', 121000, 'Cash', '', 'Chidi'],
    [5, 'expense', 'Repairs', 12500, 'Cash', 'Fixed the shop door lock', 'Owner'],
    [6, 'income', 'Sales', 209000, 'POS', 'Saturday sales', 'Amaka'],
    [6, 'expense', 'Rent', 150000, 'Bank transfer', 'Monthly shop rent', 'Owner']
  ].map((r, i) => ['sample-' + (i + 1), d(r[0]), r[1], r[2], r[3], r[4], r[5], r[6], new Date().toISOString()]);
  sheet_('Entries').getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function scheduleSummary_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendDailySummary').forEach(t => ScriptApp.deleteTrigger(t));
  const hour = Math.min(23, Math.max(0, parseInt(settings_()['close time (hour, 0-23)'], 10) || 20));
  ScriptApp.newTrigger('sendDailySummary').timeBased().atHour(hour).everyDays(1).inTimezone(TZ).create();
}

/* ---------- data helpers ---------- */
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
  return row ? { name: String(row[0]), role: String(row[2] || 'staff').toLowerCase() === 'owner' ? 'owner' : 'staff' } : null;
}
function cellDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }
function entries_() {
  const vals = sheet_('Entries').getDataRange().getValues().slice(1);
  return vals.filter(r => r[0]).map(r => ({
    id: String(r[0]), date: cellDate_(r[1]), type: r[2] === 'expense' ? 'expense' : 'income',
    category: String(r[3]), amount: Number(r[4]) || 0, method: String(r[5]), note: String(r[6]),
    by: String(r[7]), createdAt: r[8] instanceof Date ? r[8].toISOString() : String(r[8])
  }));
}

/* ---------- web app ---------- */
function doGet(e) {
  return json_({ ok: true, business: settings_()['business name'] || 'Daily books' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const me = staffByPin_(req.pin);
    if (!me) return json_({ ok: false, error: 'pin' });
    lock.waitLock(10000);
    const a = req.action;

    if (a === 'list') {
      const s = settings_();
      const all = entries_().sort((x, y) => (y.date + y.createdAt).localeCompare(x.date + x.createdAt)).slice(0, 3000);
      return json_({ ok: true, me, entries: all, settings: { name: s['business name'] || 'Daily books', ownerEmail: me.role === 'owner' ? (s['owner email'] || '') : '', closeHour: s['close time (hour, 0-23)'] || 20 }, today: today_() });
    }

    if (a === 'add') {
      const x = req.entry || {};
      const amount = Number(x.amount);
      if (!(amount > 0) || amount > 1e12) return json_({ ok: false, error: 'amount' });
      const id = Utilities.getUuid();
      const date = /^\d{4}-\d{2}-\d{2}$/.test(x.date) ? x.date : today_();
      const clean = v => String(v || '').replace(/^[=+\-@]/, "'$&").slice(0, 140);
      sheet_('Entries').appendRow([id, date, x.type === 'expense' ? 'expense' : 'income', clean(x.category), amount, clean(x.method), clean(x.note), me.name, new Date().toISOString()]);
      return json_({ ok: true, id });
    }

    if (a === 'delete') {
      const sh = sheet_('Entries'), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(req.id)) {
        const row = sh.getRange(i + 1, 1, 1, 9).getValues()[0];
        if (me.role !== 'owner' && String(row[7]) !== me.name) return json_({ ok: false, error: 'forbidden' });
        sh.deleteRow(i + 1);
        return json_({ ok: true, restore: row.map(v => v instanceof Date ? cellDate_(v) : v) });
      }
      return json_({ ok: true });
    }

    if (a === 'restore') {
      const r = req.row;
      if (!Array.isArray(r) || r.length !== 9) return json_({ ok: false, error: 'row' });
      if (me.role !== 'owner' && String(r[7]) !== me.name) return json_({ ok: false, error: 'forbidden' });
      sheet_('Entries').appendRow(r);
      return json_({ ok: true });
    }

    if (me.role !== 'owner') return json_({ ok: false, error: 'forbidden' });

    if (a === 'settings') {
      const v = req.settings || {};
      if (v.name) setSetting_('Business name', String(v.name).slice(0, 60));
      if (typeof v.ownerEmail === 'string') setSetting_('Owner email', v.ownerEmail.slice(0, 120));
      if (v.closeHour !== undefined) { setSetting_('Close time (hour, 0-23)', Math.min(23, Math.max(0, parseInt(v.closeHour, 10) || 20))); scheduleSummary_(); }
      return json_({ ok: true });
    }

    if (a === 'clearSample') {
      const sh = sheet_('Entries'), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = ids.length - 1; i >= 1; i--) if (String(ids[i][0]).indexOf('sample-') === 0) sh.deleteRow(i + 1);
      return json_({ ok: true });
    }

    if (a === 'sendNow') { sendDailySummary(); return json_({ ok: true }); }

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
  if (!to) return;
  const t = today_(), all = entries_(), day = all.filter(x => x.date === t);
  const y = new Date(); y.setDate(y.getDate() - 1);
  const yd = all.filter(x => x.date === Utilities.formatDate(y, TZ, 'yyyy-MM-dd'));
  const sum = (l, k) => l.filter(x => x.type === k).reduce((a, x) => a + x.amount, 0);
  const inc = sum(day, 'income'), exp = sum(day, 'expense'), net = inc - exp, yNet = sum(yd, 'income') - sum(yd, 'expense');
  const group = (l, key) => { const o = {}; l.forEach(x => o[x[key]] = (o[x[key]] || 0) + x.amount); return Object.entries(o).sort((a, b) => b[1] - a[1]); };
  const expCats = group(day.filter(x => x.type === 'expense'), 'category');
  const incMethods = group(day.filter(x => x.type === 'income'), 'method');
  const byWho = {}; day.forEach(x => byWho[x.by] = (byWho[x.by] || 0) + 1);
  const name = s['business name'] || 'Daily books';
  const dateText = Utilities.formatDate(new Date(), TZ, 'EEEE d MMMM yyyy');

  const lines = [
    `Money in: ${naira_(inc)} (${day.filter(x => x.type === 'income').length} entries)`,
    `Money out: ${naira_(exp)} (${day.filter(x => x.type === 'expense').length} entries)`,
    `Profit: ${naira_(net)}` + (yd.length ? ` (yesterday ${naira_(yNet)})` : '')
  ];
  if (incMethods.length) lines.push('Income by method: ' + incMethods.map(([m, v]) => `${m} ${naira_(v)}`).join(', '));
  if (expCats.length) lines.push('Spending: ' + expCats.map(([c, v]) => `${c} ${naira_(v)}`).join(', '));
  if (day.length) lines.push('Recorded by: ' + Object.entries(byWho).map(([n, c]) => `${n} (${c})`).join(', '));
  else lines.push('No entries were recorded today.');

  let comment = '';
  const key = PropertiesService.getScriptProperties().getProperty('CLAUDE_API_KEY');
  if (key && day.length) {
    try {
      const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
        payload: JSON.stringify({
          model: 'claude-haiku-5-5', max_tokens: 300,
          system: 'You write a two or three sentence end-of-day note for a small Nigerian business owner. Plain, friendly English. Point out anything unusual (big expenses, a drop or jump versus yesterday). No greetings, no sign-off, no lists, no dashes as punctuation.',
          messages: [{ role: 'user', content: `${name}, ${dateText}\n` + lines.join('\n') + '\n\nEntries:\n' + day.map(x => `${x.type} ${naira_(x.amount)} ${x.category} (${x.method}) ${x.note} by ${x.by}`).join('\n') }]
        })
      });
      const body = JSON.parse(res.getContentText());
      comment = (body.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
    } catch (err) { comment = ''; }
  }

  const plain = `${name}: ${dateText}\n\n` + (comment ? comment + '\n\n' : '') + lines.join('\n');
  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const html = `<div style="font-family:Arial,sans-serif;max-width:560px;color:#0b1f4b">
    <div style="background:#0b1f4b;color:#fff;padding:16px 20px;border-radius:12px 12px 0 0"><div style="font-size:13px;opacity:.8">${esc(dateText)}</div><div style="font-size:22px;font-weight:bold">${esc(name)}: close of day</div></div>
    <table style="width:100%;border-collapse:collapse;border:1px solid #dde3ef;border-top:0"><tr>
      <td style="padding:14px 20px"><div style="font-size:12px;color:#56637f">Money in</div><div style="font-size:20px;font-weight:bold;color:#1d4ed8">${naira_(inc)}</div></td>
      <td style="padding:14px 20px"><div style="font-size:12px;color:#56637f">Money out</div><div style="font-size:20px;font-weight:bold;color:#e0115f">${naira_(exp)}</div></td>
      <td style="padding:14px 20px;background:#e0115f;color:#fff"><div style="font-size:12px">Profit</div><div style="font-size:20px;font-weight:bold">${naira_(net)}</div></td></tr></table>
    <div style="padding:16px 20px;border:1px solid #dde3ef;border-top:0;border-radius:0 0 12px 12px;font-size:15px;line-height:1.6">
      ${comment ? `<p style="margin:0 0 12px">${esc(comment)}</p>` : ''}${lines.slice(3).map(l => `<div>${esc(l)}</div>`).join('')}
      ${yd.length ? `<div style="color:#56637f;margin-top:8px">Yesterday's profit: ${naira_(yNet)}</div>` : ''}
    </div></div>`;
  MailApp.sendEmail({ to: to, subject: `${name}: ${naira_(net)} profit today (${Utilities.formatDate(new Date(), TZ, 'd MMM')})`, body: plain, htmlBody: html });
}
