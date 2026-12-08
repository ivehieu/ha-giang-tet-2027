// Thực chi Hà Giang: lưu các khoản chi của nhóm vào tab "ThucChi" của Google Sheet này.
// Cách dùng: Tiện ích mở rộng → Apps Script → dán toàn bộ file này → Triển khai → Ứng dụng web
// (Thực thi với tư cách: Tôi · Ai có quyền truy cập: Bất kỳ ai) → copy URL kết thúc bằng /exec.

const SHEET = 'ThucChi';
const MEMBERS = ['Hiếu', 'Hiền', 'Tuệ Anh', 'Tú Anh', 'Thảo', 'Dương'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['id', 'Thời gian', 'Nội dung', 'Số tiền', 'Người trả', 'Chia cho']);
    s.setFrozenRows(1);
  }
  return s;
}

function list_() {
  const s = sheet_();
  if (s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 6).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]),
      t: r[1] instanceof Date ? r[1].getTime() : Number(r[1]) || 0,
      what: String(r[2]),
      amt: Number(r[3]) || 0,
      by: String(r[4]),
      to: String(r[5]).split(', ').filter(n => MEMBERS.indexOf(n) >= 0)
    }));
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Chặn chuỗi bị Sheets hiểu thành công thức
function safe_(v) {
  v = String(v || '').trim().slice(0, 120);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doGet() {
  return out_({ ok: true, items: list_() });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    if (d.op === 'add') {
      const amt = Math.round(Number(d.amt));
      const to = (d.to || []).filter(n => MEMBERS.indexOf(n) >= 0);
      if (!(amt > 0 && amt <= 1e9) || MEMBERS.indexOf(d.by) < 0 || !to.length || !String(d.what || '').trim()) {
        return out_({ ok: false, error: 'invalid', items: list_() });
      }
      const id = String(d.id || Utilities.getUuid()).replace(/[^\w-]/g, '').slice(0, 40);
      s.appendRow([id, new Date(), safe_(d.what), amt, d.by, to.join(', ')]);
    } else if (d.op === 'del') {
      const last = s.getLastRow();
      if (last >= 2) {
        const ids = s.getRange(2, 1, last - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0]) === String(d.id)) s.deleteRow(i + 2);
        }
      }
    }
    return out_({ ok: true, items: list_() });
  } finally {
    lock.releaseLock();
  }
}
