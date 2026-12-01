/**
 * Sổ chi tiêu Hàng Châu – Thượng Hải
 * Dán toàn bộ file này vào sheet "Shanghai 2026 Trip" > Tiện ích mở rộng > Apps Script.
 * Mã chỉ tạo thêm 2 tab "Chi tiêu thực tế" và "Tổng hợp chi tiêu", không sửa các tab đang có.
 * 1) Đổi GROUP_KEY thành mã nhóm của bạn (ví dụ 6 chữ số), chỉ chia cho người trong đoàn.
 * 2) Chọn hàm setup > Chạy (cấp quyền lần đầu). Cập nhật mã sau này: dán đè, Lưu, chạy lại setup.
 * 3) Triển khai > Tùy chọn triển khai mới > Ứng dụng web
 *    - Thực thi dưới dạng: Tôi
 *    - Người có quyền truy cập: Bất kỳ ai
 *    Sao chép URL kết thúc bằng /exec và dán vào trang (mục Chi tiêu > Kết nối Google Sheet).
 */
const GROUP_KEY = 'DOI_MA_NHOM_O_DAY';

const TAB = 'Chi tiêu thực tế';
const SUM = 'Tổng hợp chi tiêu';
const TZ = 'Asia/Ho_Chi_Minh';
const RATE = 4000; // tỷ giá tạm tính đ/¥, sửa được ở ô G1 tab Tổng hợp chi tiêu
const MEMBERS = ['Tuấn', 'PA', 'C. Phương', 'A. Hưng'];
const HEAD = ['ID', 'Ngày', 'Hoạt động', 'Số tiền', 'Tiền tệ', 'Người trả', 'Người tham gia',
  'Số người', 'Mỗi người', 'Ghi chú', 'Người nhập', 'Cập nhật lúc', 'upd'];
const C = { id: 1, date: 2, act: 3, amt: 4, cur: 5, payer: 6, parts: 7, n: 8, each: 9, note: 10, by: 11, at: 12, upd: 13 };

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB, ss.getSheets().length);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD])
    .setFontWeight('bold').setBackground('#ede7ff').setFontColor('#2b2540');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('D2:D').setNumberFormat('#,##0.##');
  sh.getRange('I2:I').setNumberFormat('#,##0.##');
  sh.getRange('M:M').setNumberFormat('0');
  sh.setColumnWidth(3, 260); sh.setColumnWidth(7, 220); sh.setColumnWidth(10, 200);
  sh.hideColumns(C.id); sh.hideColumns(C.upd);

  const su = ss.getSheetByName(SUM) || ss.insertSheet(SUM, ss.getSheets().length);
  su.clear();
  const T = "'" + TAB + "'!";
  su.getRange(1, 1, 1, 4).setValues([['Thành viên', 'Đã chi (¥)', 'Quy đổi VND', 'Số khoản']])
    .setFontWeight('bold').setBackground('#ede7ff');
  su.getRange('F1:G1').setValues([['Tỷ giá (đ/¥)', RATE]]).setFontWeight('bold');
  MEMBERS.forEach(function (m, i) {
    const r = i + 2;
    const hit = 'ISNUMBER(SEARCH(", "&$A' + r + '&",",", "&' + T + 'G2:G&","))';
    su.getRange(r, 1).setValue(m);
    su.getRange(r, 2).setFormula('=SUMPRODUCT((' + T + 'E2:E="¥")*' + hit + '*' + T + 'I2:I)');
    su.getRange(r, 3).setFormula('=B' + r + '*$G$1');
    su.getRange(r, 4).setFormula('=SUMPRODUCT((' + T + 'E2:E="¥")*' + hit + ')');
  });
  const t = MEMBERS.length + 2;
  su.getRange(t, 1).setValue('Tổng');
  su.getRange(t, 2).setFormula('=SUM(B2:B' + (t - 1) + ')');
  su.getRange(t, 3).setFormula('=B' + t + '*$G$1');
  su.getRange(t, 1, 1, 4).setFontWeight('bold').setBackground('#f6f2ff');
  su.getRange(2, 2, MEMBERS.length + 1, 1).setNumberFormat('#,##0.##');
  su.getRange(2, 3, MEMBERS.length + 1, 1).setNumberFormat('#,##0');
  su.getRange(t + 2, 1).setValue('Đã chi = phần của mỗi người trong các khoản có tham gia (chia đều). Ai trả hộ ai tính khi kết thúc chuyến đi.')
    .setFontStyle('italic');
  su.setColumnWidth(1, 120); su.setColumnWidth(6, 110);
  su.setFrozenRows(1);
}

const PLAN_GID = 1047724975; // tab "Detailed December plan"

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'plan') return out(readPlan());
  return out({ ok: true, msg: 'Sổ chi tiêu Hàng Châu – Thượng Hải đang chạy' });
}

/** Trả lịch trình cho trang web: giá trị hiển thị, link Amap / Google Maps, màu nền cột Hoạt động. */
function readPlan() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheets().filter(function (s) { return s.getSheetId() === PLAN_GID; })[0];
  if (!sh) return { ok: false, error: 'Không tìm thấy tab lịch trình' };
  const rng = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 16));
  const vals = rng.getDisplayValues(), rich = rng.getRichTextValues(), fx = rng.getFormulas(), bg = rng.getBackgrounds();
  const link = function (i, j) {
    const f = fx[i][j];
    const m = f && f.match(/HYPERLINK\(\s*"([^"]+)"/i);
    if (m) return m[1];
    const r = rich[i][j];
    if (!r) return '';
    if (r.getLinkUrl()) return r.getLinkUrl();
    const runs = r.getRuns();
    for (let k = 0; k < runs.length; k++) if (runs[k].getLinkUrl()) return runs[k].getLinkUrl();
    return '';
  };
  let start = vals.findIndex(function (r) { return String(r[0]).trim() === 'Ngày'; });
  if (start < 0) start = 0;
  const rows = [];
  for (let i = start + 1; i < vals.length; i++) {
    const c = vals[i].map(function (v) { return String(v).trim(); });
    if (!c.join('')) continue;
    rows.push({ c: c, am: link(i, 7), gm: link(i, 8), bg: bg[i][3] });
  }
  return { ok: true, at: Utilities.formatDate(new Date(), TZ, 'HH:mm dd/MM/yyyy'), rate: vals[1] ? vals[1][1] : '',
    head: vals[start] || [], rows: rows };
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'Dữ liệu gửi lên không hợp lệ' }); }
  if (String(body.key || '') !== GROUP_KEY) return out({ ok: false, error: 'Sai mã nhóm' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (body.type === 'check') return out(handleCheck(body.items || []));
    let sh = SpreadsheetApp.getActive().getSheetByName(TAB);
    if (!sh) { setup(); sh = SpreadsheetApp.getActive().getSheetByName(TAB); }
    (body.items || []).forEach(function (it) { apply(sh, it); });
    const last = sh.getLastRow();
    if (last > 2) sh.getRange(2, 1, last - 1, HEAD.length).sort([{ column: C.date, ascending: true }, { column: C.upd, ascending: true }]);
    return out({ ok: true, items: readAll(sh), url: SpreadsheetApp.getActive().getUrl() });
  } finally {
    lock.releaseLock();
  }
}

function findRow(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, C.id, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function apply(sh, it) {
  if (!it || !it.id) return;
  const r = findRow(sh, it.id);
  if (it.del) { if (r > 0) sh.deleteRow(r); return; }
  const parts = (it.parts || []).map(String).filter(String);
  const amt = Number(it.amt) || 0;
  if (!parts.length || amt <= 0) return;
  const p = String(it.date || '').split('-');
  const date = p.length === 3 ? new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])) : '';
  const row = [String(it.id), date, String(it.act || ''), amt, it.cur === 'CNY' ? '¥' : 'VND',
    String(it.payer || ''), parts.join(', '), parts.length, amt / parts.length,
    String(it.note || ''), String(it.by || ''), Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'), Number(it.upd) || Date.now()];
  if (r > 0) {
    const old = Number(sh.getRange(r, C.upd).getValue()) || 0;
    if (row[12] >= old) sh.getRange(r, 1, 1, row.length).setValues([row]);
  } else {
    sh.appendRow(row);
  }
}

function readAll(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEAD.length).getValues()
    .filter(function (v) { return v[0] !== ''; })
    .map(function (v) {
      const d = v[C.date - 1];
      return {
        id: String(v[0]),
        date: d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d),
        act: String(v[2]), amt: Number(v[3]) || 0, cur: v[4] === '¥' ? 'CNY' : 'VND',
        payer: String(v[5]), parts: String(v[6]).split(',').map(function (s) { return s.trim(); }).filter(String),
        note: String(v[9]), by: String(v[10]), upd: Number(v[12]) || 0
      };
    });
}

/* ===== Checklist dùng chung ===== */
const CK_TAB = 'Checklist';
const CK_HEAD = ['ID', 'Việc', 'Ghi chú', 'Xong', 'Người thêm', 'Người đánh dấu xong', 'Cập nhật lúc', 'ord', 'dt', 'upd'];

function ckSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CK_TAB);
  if (!sh) {
    sh = ss.insertSheet(CK_TAB, ss.getSheets().length);
    sh.getRange(1, 1, 1, CK_HEAD.length).setValues([CK_HEAD]).setFontWeight('bold').setBackground('#fde1ec');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.setColumnWidth(2, 280); sh.setColumnWidth(3, 220);
    sh.hideColumns(1); sh.hideColumns(8, 3);
  }
  return sh;
}

function handleCheck(items) {
  const sh = ckSheet();
  items.forEach(function (it) {
    if (!it || !it.id) return;
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const idx = ids.indexOf(String(it.id));
    const r = idx >= 0 ? idx + 2 : -1;
    if (it.del) { if (r > 0) sh.deleteRow(r); return; }
    if (!String(it.t || '').trim()) return;
    const row = [String(it.id), String(it.t), String(it.n || ''), !!it.done, String(it.by || ''), String(it.dby || ''),
      Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'), Number(it.ord) || Date.now(), Number(it.dt) || 0, Number(it.upd) || Date.now()];
    if (r > 0) {
      const old = Number(sh.getRange(r, 10).getValue()) || 0;
      if (row[9] >= old) sh.getRange(r, 1, 1, row.length).setValues([row]);
    } else sh.appendRow(row);
  });
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 4, last - 1, 1).insertCheckboxes();
    if (last > 2) sh.getRange(2, 1, last - 1, CK_HEAD.length).sort([{ column: 4, ascending: true }, { column: 8, ascending: true }, { column: 9, ascending: true }]);
  }
  return { ok: true, items: readCk(sh) };
}

/** Đọc checklist; dòng thêm tay trong sheet (chưa có ID) được tự gán ID. Tick trực tiếp trong sheet cũng được. */
function readCk(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rng = sh.getRange(2, 1, last - 1, CK_HEAD.length), v = rng.getValues();
  let changed = false;
  v.forEach(function (r, i) {
    if (!r[0] && String(r[1]).trim()) { r[0] = 'r' + Date.now().toString(36) + i; r[7] = r[7] || Date.now() + i; changed = true; }
  });
  if (changed) rng.setValues(v);
  return v.filter(function (r) { return r[0] && String(r[1]).trim(); }).map(function (r) {
    return { id: String(r[0]), t: String(r[1]), n: String(r[2]), done: r[3] === true || String(r[3]).toUpperCase() === 'TRUE',
      by: String(r[4]), dby: String(r[5]), ord: Number(r[7]) || 0, dt: Number(r[8]) || 0, upd: Number(r[9]) || 0 };
  });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
