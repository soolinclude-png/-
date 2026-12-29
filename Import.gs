const IMPORT_FOLDER_ID = '1SWmcWWxx1_njEC8dTYFgJ3ktMC3seWvK';

const key_ = s => String(s).toLowerCase().replace(/[^a-z0-9ก-๙]/g, '');

function date_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
}

// รันฟังก์ชันนี้เพื่อนำเข้าข้อมูล (รันซ้ำได้ ไม่เกิดรายการซ้ำ)
function importHistory() {
  load(); // สร้างแท็บแอปและดึงชื่อร้านจากไดรฟ์ก่อน
  const found = {}, info = {};
  const files = [];
  const it = DriveApp.getFolderById(IMPORT_FOLDER_ID).getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  files.forEach(file => {
    const ss = SpreadsheetApp.openById(file.getId());
    const tz = ss.getSpreadsheetTimeZone();
    const values = name => {
      const s = ss.getSheetByName(name);
      return s ? s.getDataRange().getValues() : [];
    };
    const job = (d, shop) => {
      const id = 'IMP-' + d + '-' + key_(shop);
      return found[id] || (found[id] = { id: id, shop: shop, d: d, who: '', team: [], open: false, note: '', sent: '' });
    };
    let audit = 0, count = 0;

    values('ตรวจGAudit').slice(1).forEach(r => {
      const d = date_(r[0], tz), shop = String(r[1]).trim();
      if (!d || !shop) return;
      const j = job(d, shop);
      j.who = String(r[2]).trim();
      j.open = j.who !== '' && j.who !== 'ไม่มีตรวจ';
      j.sent = date_(r[4], tz);
      j.note = String(r[7] || '').trim();
      audit++;
    });

    const rows = values('KPIนับร้าน');
    let h = -1, c = -1;
    rows.some((r, i) => {
      const x = r.findIndex((v, n) => String(v).trim() === 'Date' && String(r[n + 1]).trim() === 'Shop');
      if (x >= 0) { h = i; c = x; }
      return x >= 0;
    });
    if (h >= 0) {
      const names = rows[h].slice(c + 3, c + 11).map(v => String(v).trim());
      rows.slice(h + 1).forEach(r => {
        const d = date_(r[c], tz), shop = String(r[c + 1]).trim();
        if (!d || !shop) return;
        job(d, shop).team = names.filter((n, i) => String(r[c + 3 + i]).toUpperCase() === 'TRUE');
        count++;
      });
    }

    values('DATA').slice(1).forEach(r => {
      const n = String(r[3]).trim();
      if (n) info[key_(n)] = { size: String(r[4]).trim(), area: String(r[5]).trim() };
    });
    console.log(file.getName() + ': ตรวจ ' + audit + ' แถว, นับร้าน ' + count + ' แถว');
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const shops = read_(TABS.shops);
    const byKey = {};
    shops.forEach(s => byKey[key_(s.n)] = s);
    const missing = {};
    const have = new Set();
    read_(TABS.jobs).forEach(j => { have.add(j.id); have.add(j.d + key_(j.shop)); });
    const add = [];
    Object.values(found).forEach(j => {
      const k = key_(j.shop);
      if (!byKey[k]) {
        // ร้านที่ไม่มีในโฟลเดอร์ไดรฟ์ ถือว่าปิดหลังวันตรวจล่าสุด
        byKey[k] = missing[k] = { n: j.shop, size: '', area: 'กรุงเทพ', closed: j.d };
        shops.push(byKey[k]);
      }
      if (missing[k] && j.d > missing[k].closed) missing[k].closed = j.d;
      j.shop = byKey[k].n;
      if (!have.has(j.id) && !have.has(j.d + k)) add.push(j);
    });
    shops.forEach(s => {
      const x = info[key_(s.n)];
      if (x) { s.size = x.size || s.size; s.area = x.area || s.area; }
    });
    write_(TABS.shops, 2, shops);
    write_(TABS.jobs, sheet_(TABS.jobs).getLastRow() + 1, add.map(j =>
      Object.assign({}, j, { team: j.team.join(','), open: j.open ? '1' : '' })));
    console.log('เพิ่มรายการใหม่ ' + add.length + ' รายการ');
    console.log('ร้านที่ไม่พบในไดรฟ์ (ตั้งเป็นปิด กรุณาตรวจสอบ):\n' +
      Object.values(missing).map(s => s.n).join('\n'));
  } finally {
    lock.releaseLock();
  }
}

function write_(t, start, items) {
  if (!items.length) return;
  const s = sheet_(t);
  const need = start + items.length - 1 - s.getMaxRows();
  if (need > 0) s.insertRowsAfter(s.getMaxRows(), need);
  const rows = items.map(o => t.cols.map(c => {
    const v = String(o[c] == null ? '' : o[c]);
    return /^[=+]/.test(v) ? "'" + v : v;
  }));
  s.getRange(start, 1, rows.length, t.cols.length).setNumberFormat('@').setValues(rows);
}
