// Lucky Wheel 2 - per-outlet stock, outlet logins and prize record (Google Sheets)
const KEY = 'LW2-5dcf1200148849bf';                       // must match the game and monitor files
const HQ_PASSWORD = '0612';                  // head office
const OUTLET_PASSWORDS = { PPL: '0001', BB: '8888', JW: '1000', KV: '8880' };
const OUTLETS = Object.keys(OUTLET_PASSWORDS);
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
];   // [prize, total pieces] - the total is split evenly between the outlets the first time you run setup

function log_() { return SpreadsheetApp.getActive().getSheetByName('Log'); }
function stock_() { return SpreadsheetApp.getActive().getSheetByName('Stock'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function err_(m, extra) { return json_(Object.assign({ ok: false, error: m }, extra || {})); }
function auth_(pw) {
  pw = String(pw || '');
  if (pw === HQ_PASSWORD) return { role: 'hq' };
  for (const o of OUTLETS) if (OUTLET_PASSWORDS[o] === pw) return { role: 'outlet', outlet: o };
  return null;
}

// Run this once: creates the Log and Stock tabs
function setup() {
  const ss = SpreadsheetApp.getActive(), n = OUTLETS.length, COLS = 'BCDEFGHI';
  if (!log_()) {
    const log = ss.insertSheet('Log');
    log.appendRow(['Time', 'Status', 'Outlet', 'Prize', 'Spin ID', 'Claimed Time']);
    log.setFrozenRows(1); log.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  if (!stock_()) {
    const st = ss.insertSheet('Stock');
    st.appendRow(['Prize'].concat(OUTLETS.map(o => o + ' stock'), OUTLETS.map(o => o + ' left'), ['Total left']));
    PRIZES.forEach((p, i) => {
      const r = i + 2, base = Math.floor(p[1] / n), extra = p[1] % n;
      const alloc = OUTLETS.map((o, k) => base + (k < extra ? 1 : 0));
      const left = OUTLETS.map((o, k) => '=' + COLS[k] + r + '-COUNTIFS(Log!$D:$D,$A' + r + ',Log!$C:$C,"' + o + '",Log!$B:$B,"Claimed")');
      st.appendRow([p[0]].concat(alloc, left, ['=SUM(F' + r + ':I' + r + ')']));
    });
    st.setFrozenRows(1); st.getRange(1, 1, 1, 2 * n + 2).setFontWeight('bold'); st.setColumnWidth(1, 380);
  }
}

function prizes_() {
  SpreadsheetApp.flush();
  const s = stock_(), n = OUTLETS.length;
  const v = s.getRange(2, 1, s.getLastRow() - 1, 2 * n + 2).getValues();
  return v.map(r => ({
    name: String(r[0]),
    alloc: OUTLETS.map((o, k) => Number(r[1 + k])),
    left: OUTLETS.map((o, k) => Number(r[1 + n + k]))
  }));
}
function pending_(outlet) {
  const l = log_(), n = l.getLastRow();
  if (n < 2) return null;
  const v = l.getRange(2, 1, n - 1, 6).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][1] === 'Spun' && v[i][2] === outlet) return { spinId: v[i][4], prize: v[i][3] };
  return null;
}
function row_(id) {
  const f = log_().getRange('E:E').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}
function state_(outlet) {
  const k = OUTLETS.indexOf(outlet);
  return json_({ ok: true, outlet: outlet, prizes: prizes_().map(p => ({ name: p.name, alloc: p.alloc[k], left: p.left[k] })), pending: pending_(outlet) });
}
function dash_() {
  const ps = prizes_(), l = log_(), n = l.getLastRow(), tz = Session.getScriptTimeZone();
  const v = n > 1 ? l.getRange(2, 1, n - 1, 6).getValues() : [];
  const claimed = v.filter(r => r[1] === 'Claimed');
  return json_({
    ok: true,
    outlets: OUTLETS.map((o, k) => {
      const alloc = ps.reduce((a, p) => a + p.alloc[k], 0), left = ps.reduce((a, p) => a + p.left[k], 0);
      return { name: o, alloc: alloc, left: left, given: alloc - left, waiting: v.filter(r => r[1] === 'Spun' && r[2] === o).length };
    }),
    prizes: ps.map(p => ({ name: p.name, alloc: p.alloc, left: p.left })),
    recent: claimed.slice(-20).reverse().map(r => ({ time: Utilities.formatDate(new Date(r[5] || r[0]), tz, 'dd/MM HH:mm'), outlet: r[2], prize: r[3] }))
  });
}

function doGet() { return json_({ ok: true, info: 'Lucky Wheel 2' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return err_('Bad request'); }
  if (b.key !== KEY) return err_('Bad key');
  const who = auth_(b.pw);
  if (!who) return err_('Wrong password');
  if (b.action === 'login') return json_({ ok: true, role: who.role, outlet: who.outlet || '' });
  if (b.action === 'dashboard') return who.role === 'hq' ? dash_() : err_('Head office only.');
  if (b.action === 'state') return who.role === 'outlet' ? state_(who.outlet) : err_('Use an outlet password.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const l = log_();
    if (b.action === 'spin') {
      if (who.role !== 'outlet') return err_('Use an outlet password.');
      const pd = pending_(who.outlet);
      if (pd) return err_('A spin is waiting to be claimed.', { pending: pd });
      const k = OUTLETS.indexOf(who.outlet);
      const ps = prizes_().filter(p => p.left[k] > 0);
      if (!ps.length) return err_('No gifts left for this outlet. Ask head office to add stock.');
      let r = Math.random() * ps.reduce((a, p) => a + p.left[k], 0), pick = ps[0];
      for (const p of ps) { r -= p.left[k]; if (r <= 0) { pick = p; break; } }
      const id = Utilities.getUuid().slice(0, 8);
      l.appendRow([new Date(), 'Spun', who.outlet, pick.name, id, '']);
      return json_({ ok: true, spinId: id, prize: pick.name });
    }
    if (b.action === 'claim') {
      if (who.role !== 'outlet') return err_('Use an outlet password.');
      const row = row_(b.spinId);
      if (!row) return err_('Spin not found.', { closed: true });
      const rec = l.getRange(row, 1, 1, 6).getValues()[0];
      if (rec[2] !== who.outlet) return err_('This spin belongs to another outlet.', { closed: true });
      if (rec[1] !== 'Spun') return err_('This spin is already closed.', { closed: true });
      const k = OUTLETS.indexOf(who.outlet);
      const p = prizes_().find(x => x.name === rec[3]);
      if (!p || p.left[k] < 1) { l.getRange(row, 2).setValue('Sold out'); return err_('This prize just ran out. Spin again.', { closed: true }); }
      l.getRange(row, 2).setValue('Claimed');
      l.getRange(row, 6).setValue(new Date());
      return json_({ ok: true });
    }
    if (b.action === 'void') {
      if (String(b.hq || '') !== HQ_PASSWORD) return err_('Wrong head office password');
      const row = row_(b.spinId);
      if (row && l.getRange(row, 2).getValue() === 'Spun') l.getRange(row, 2).setValue('Cancelled');
      return json_({ ok: true });
    }
    if (b.action === 'reset') {
      if (who.role !== 'hq') return err_('Head office only.');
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
