// Christmas Lucky Spin: live board storage.
// Paste into Extensions > Apps Script of a new Google Sheet, then deploy as a Web app.
const SHEET = 'Draws';
const HEAD = ['Draw ID', 'Name', 'Gives to', 'Spun at', 'Person key', 'Organizer key', 'Event', 'Budget', 'Date', 'Gift'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  let out;
  try {
    lock.waitLock(20000);
    out = handle(JSON.parse(e.postData.contents));
  } catch (err) {
    out = { error: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName(SHEET);
  if (!s) {
    s = book.insertSheet(SHEET);
    s.appendRow(HEAD);
  }
  return s;
}

function handle(req) {
  const s = sheet();
  const rows = s.getDataRange().getDisplayValues()
    .map((v, n) => ({ row: n + 1, id: v[0], name: v[1], to: v[2], spun: v[3], key: v[4], admin: v[5], t: v[6], b: v[7], d: v[8], gift: v[9] || '' }))
    .filter(r => r.row > 1 && r.id === req.id);

  if (req.action === 'create') {
    if (rows.length) throw new Error('这个抽签已经存在了。');
    const p = req.people;
    if (!req.id || !req.admin || !Array.isArray(p) || p.length < 3 || p.length > 200) throw new Error('抽签资料不对。');
    const values = p.map(x => [req.id, x.name, x.to, '', x.key, req.admin, req.t || '', req.b || '', req.d || '', x.gift || '']
      .map(v => String(v).slice(0, 100)));
    // plain text format, so a name starting with "=" is never run as a formula
    s.getRange(s.getLastRow() + 1, 1, values.length, HEAD.length).setNumberFormat('@').setValues(values);
    return { ok: true };
  }

  if (!rows.length) throw new Error('找不到这个抽签。');
  const info = { t: rows[0].t, b: rows[0].b, d: rows[0].d, n: rows.map(r => r.name), g: rows.map(r => r.gift) };

  if (req.action === 'admin') {
    if (req.admin !== rows[0].admin) throw new Error('没有权限。');
    return Object.assign(info, { people: rows.map(r => ({ name: r.name, to: r.to, spun: r.spun, key: r.key, gift: (rows.find(x => x.name === r.to) || {}).gift })) });
  }

  let mine = rows.findIndex(r => req.key && r.key === req.key);
  if (req.action === 'spin') {
    if (mine < 0) {
      mine = req.i;
      if (!rows[mine]) throw new Error('请选你的名字。');
      if (rows[mine].spun) throw new Error('这个名字已经抽过了。如果不是你抽的，或你忘了结果，请问主办人。');
    }
    const r = rows[mine];
    if (!r.spun) {
      r.spun = new Date().toISOString();
      s.getRange(r.row, 4).setNumberFormat('@').setValue(r.spun);
    }
    return { i: mine, to: r.to, key: r.key };
  }

  if (req.action === 'view') {
    const me = mine < 0 ? null : { i: mine, to: rows[mine].spun ? rows[mine].to : null };
    // Only the caller's own name is sent; everyone else's is left out.
    const board = rows.map((r, i) => ({ r, i })).filter(x => x.r.spun)
      .map(x => ({ from: x.i === mine ? x.r.name : null, to: x.r.to }))
      .sort((a, b) => a.to.localeCompare(b.to));
    return Object.assign(info, { me, board });
  }
  throw new Error('不明的请求。');
}
