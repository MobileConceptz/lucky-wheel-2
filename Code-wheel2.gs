// Lucky Wheel 2 - stock, outlets and prize record in Google Sheets
const KEY = 'LW2-5dcf1200148849bf';              // must match the game and monitor files
const MANAGER_PASSWORD = '0612';    // reset stock, cancel a spin, open the monitor
const PRIZES = [
  ['Travel Nylon Bag', 15],
  ['Glass Water Bottle', 5],
  ['Phone Stand', 10],
  ['Short Lanyard Type C Data Cable', 5],
  ['Glass Mug', 5],
  ['Electric Toothbrush', 5],
  ['TWS Bluetooth Headset', 5],
  ['Glass Cleaner', 10],
  ['Waterproof Bag', 5],
  ['Phone Suction Pad', 10],
  ['$5 Credits (SIMBA and EIGHT only)', 5],
  ['FREE New SIM (CircleLife) 2 Mth 5G Unlimited DATA', 30],
  ['Clip On Fan', 3]
];

function log_() { return SpreadsheetApp.getActive().getSheetByName('Log'); }
function stock_() { return SpreadsheetApp.getActive().getSheetByName('Stock'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function err_(m, extra) { return json_(Object.assign({ ok: false, error: m }, extra || {})); }

// Run this once: creates the Stock, Log and Outlets tabs
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!log_()) {
    const log = ss.insertSheet('Log');
    log.appendRow(['Time', 'Status', 'Outlet', 'Prize', 'Invoice No.', 'Customer Name', 'Customer Phone', 'Spin ID', 'Claimed Time']);
    log.setFrozenRows(1); log.getRange(1, 1, 1, 9).setFontWeight('bold');
    log.getRange('G:G').setNumberFormat('@');
  }
  if (!stock_()) {
    const st = ss.insertSheet('Stock');
    st.appendRow(['Prize', 'Total', 'Given', 'Left']);
    PRIZES.forEach((p, i) => {
      const r = i + 2;
      st.appendRow([p[0], p[1], '=COUNTIFS(Log!D:D,A' + r + ',Log!B:B,"Claimed")', '=B' + r + '-C' + r]);
    });
    st.setFrozenRows(1); st.getRange(1, 1, 1, 4).setFontWeight('bold'); st.setColumnWidth(1, 380);
  }
  if (!ss.getSheetByName('Outlets')) {
    const o = ss.insertSheet('Outlets');
    o.appendRow(['Outlet']);
    ['PPL', 'BB', 'KV', 'JW', 'Outlet 5'].forEach(n => o.appendRow([n]));
    o.getRange(1, 1).setFontWeight('bold');
    o.getRange('D1').setValue('Outlet names are in column A. Replace Outlet 5 with the fifth outlet name.');
  }
}

function outlets_() {
  const s = SpreadsheetApp.getActive().getSheetByName('Outlets');
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()).filter(x => x);
}
function prizes_() {
  SpreadsheetApp.flush();
  const s = stock_(), v = s.getRange(2, 1, s.getLastRow() - 1, 4).getValues();
  return v.map(r => ({ name: String(r[0]), total: Number(r[1]), given: Number(r[2]), left: Number(r[3]) }));
}
function pending_(outlet) {
  const l = log_(), n = l.getLastRow();
  if (n < 2) return null;
  const v = l.getRange(2, 1, n - 1, 9).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][1] === 'Spun' && v[i][2] === outlet) return { spinId: v[i][7], prize: v[i][3] };
  return null;
}
function row_(id) {
  const f = log_().getRange('H:H').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}
function dash_(b) {
  if (b.password !== MANAGER_PASSWORD) return err_('Wrong password');
  const tz = Session.getScriptTimeZone(), l = log_(), n = l.getLastRow();
  const v = n > 1 ? l.getRange(2, 1, n - 1, 9).getValues() : [];
  const claimed = v.filter(r => r[1] === 'Claimed');
  return json_({
    ok: true,
    prizes: prizes_(),
    outlets: outlets_().map(o => ({ name: o, count: claimed.filter(r => r[2] === o).length })),
    recent: claimed.slice(-15).reverse().map(r => ({ time: Utilities.formatDate(new Date(r[8] || r[0]), tz, 'dd/MM HH:mm'), outlet: r[2], prize: r[3] })),
    waiting: v.filter(r => r[1] === 'Spun').length
  });
}

function doGet(e) {
  if (e.parameter.key !== KEY) return err_('Bad key');
  return json_({ ok: true, prizes: prizes_(), outlets: outlets_(), pending: pending_(e.parameter.outlet || '') });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return err_('Bad request'); }
  if (b.key !== KEY) return err_('Bad key');
  if (b.action === 'dashboard') return dash_(b);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const l = log_();
    if (b.action === 'spin') {
      if (!b.outlet) return err_('Select an outlet first.');
      const pd = pending_(b.outlet);
      if (pd) return err_('A spin is waiting to be claimed.', { pending: pd });
      const ps = prizes_().filter(p => p.left > 0);
      if (!ps.length) return err_('All gifts are given.');
      let r = Math.random() * ps.reduce((a, p) => a + p.left, 0), pick = ps[0];
      for (const p of ps) { r -= p.left; if (r <= 0) { pick = p; break; } }
      const id = Utilities.getUuid().slice(0, 8);
      l.appendRow([new Date(), 'Spun', b.outlet, pick.name, '', '', '', id, '']);
      return json_({ ok: true, spinId: id, prize: pick.name });
    }
    if (b.action === 'claim') {
      const row = row_(b.spinId);
      if (!row) return err_('Spin not found.', { closed: true });
      const rec = l.getRange(row, 1, 1, 9).getValues()[0];
      if (rec[1] !== 'Spun') return err_('This spin is already closed.', { closed: true });
      const p = prizes_().find(x => x.name === rec[3]);
      if (!p || p.left < 1) { l.getRange(row, 2).setValue('Sold out'); return err_('This prize just ran out. Spin again.', { closed: true }); }
      l.getRange(row, 2).setValue('Claimed');
      l.getRange(row, 5, 1, 2).setValues([[b.invoice, b.name]]);
      l.getRange(row, 7).setNumberFormat('@').setValue(b.phone);
      l.getRange(row, 9).setValue(new Date());
      return json_({ ok: true });
    }
    if (b.action === 'void') {
      if (b.password !== MANAGER_PASSWORD) return err_('Wrong password');
      const row = row_(b.spinId);
      if (row && l.getRange(row, 2).getValue() === 'Spun') l.getRange(row, 2).setValue('Cancelled');
      return json_({ ok: true });
    }
    if (b.action === 'reset') {
      if (b.password !== MANAGER_PASSWORD) return err_('Wrong password');
      if (l.getLastRow() > 1) {
        const name = 'Log ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
        l.copyTo(SpreadsheetApp.getActive()).setName(name);
        l.deleteRows(2, l.getLastRow() - 1);
      }
      return json_({ ok: true });
    }
    return err_('Unknown action');
  } catch (x) {
    return err_('Server error: ' + x.message);
  } finally {
    lock.releaseLock();
  }
}
