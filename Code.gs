const SHEET_ID = '1sp9sjZjCJ8zIGgfStWzOlSsPb0WIpLpJNuvOikPOB3w';
const FOLDER_ID = '1F55R-GXhjl3ld1NjSB-weP4JJ-AouVPL';
const TABS = {
  shops: { name: 'APP_SHOPS', cols: ['n', 'size', 'area', 'closed'], key: 'n' },
  jobs: { name: 'APP_JOBS', cols: ['id', 'shop', 'd', 'who', 'team', 'open', 'note', 'sent'], key: 'id' },
  staff: { name: 'APP_STAFF', cols: ['id', 'n', 'off'], key: 'id' }
};

// ใส่รหัสไฟล์ icon-192.png ใน Drive (แชร์แบบ "ทุกคนที่มีลิงก์")
const ICON_ID = '1LIlqSANgnebfXzW0u5OSESmpB7eoUCHY';

function doGet() {
  const out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('KPI ตรวจร้าน')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  if (ICON_ID) out.setFaviconUrl('https://drive.google.com/uc?id=' + ICON_ID + '&format=png');
  return out;
}

function sheet_(t) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(t.name);
  if (!s) {
    s = ss.insertSheet(t.name);
    s.getRange(1, 1, s.getMaxRows(), t.cols.length).setNumberFormat('@');
    s.appendRow(t.cols);
  }
  return s;
}

function read_(t) {
  return sheet_(t).getDataRange().getDisplayValues().slice(1)
    .map(r => Object.fromEntries(t.cols.map((c, i) => [c, r[i]])));
}

function upsert_(t, items) {
  if (!items.length) return;
  const s = sheet_(t);
  const k = t.cols.indexOf(t.key);
  const rows = s.getDataRange().getDisplayValues();
  items.forEach(item => {
    const row = t.cols.map(c => String(item[c] == null ? '' : item[c]));
    let i = rows.findIndex((r, n) => n > 0 && r[k] === String(item[t.key]));
    if (i < 0) rows.push(row); else rows[i] = row;
  });
  if (rows.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), rows.length - s.getMaxRows() + 100);
  const out = rows.map(r => r.slice(0, t.cols.length).map(v => /^[=+]/.test(v) ? "'" + v : v));
  s.getRange(1, 1, out.length, t.cols.length).setNumberFormat('@').setValues(out);
}

function load() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // เพิ่มร้านใหม่จากโฟลเดอร์ไดรฟ์
    const have = new Set(read_(TABS.shops).map(s => s.n));
    const it = DriveApp.getFolderById(FOLDER_ID).getFolders();
    const fresh = [];
    while (it.hasNext()) {
      const n = it.next().getName().trim();
      if (!have.has(n)) { have.add(n); fresh.push({ n: n }); }
    }
    upsert_(TABS.shops, fresh);
    return {
      shops: read_(TABS.shops),
      staff: read_(TABS.staff),
      jobs: read_(TABS.jobs).map(j => Object.assign(j, {
        team: j.team ? j.team.split(',') : [], open: j.open === '1'
      }))
    };
  } finally {
    lock.releaseLock();
  }
}

function saveChanges(shops, jobs, staff) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    upsert_(TABS.staff, staff || []);
    upsert_(TABS.shops, shops);
    upsert_(TABS.jobs, jobs.map(j => Object.assign({}, j, {
      team: j.team.join(','), open: j.open ? '1' : ''
    })));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
