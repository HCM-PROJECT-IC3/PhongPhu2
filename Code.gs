/**
 * Apps Script cho Tin học Nhí
 *  - Ghi kết quả bài làm vào sheet "KetQua" + trả bảng xếp hạng.
 *  - Lưu ngân hàng câu hỏi (sheet "NganHang") và đề HK1 dạng dễ đọc (sheet "DeThi_HK1").
 *  - Lưu danh sách học sinh – CHỈ họ tên + lớp (sheet "HocSinh").
 *  - Nhận bài thực hành (sheet "ThucHanh") và tệp đính kèm (thư mục Drive "Tin học Nhí - Bài thực hành").
 *
 * Cách dùng: mở Google Sheet > Tiện ích mở rộng > Apps Script > dán mã này > Lưu.
 *   1) Chạy hàm caiMatKhau() một lần (đổi MAT_KHAU_MOI bên dưới trước) để đặt mật khẩu nạp dữ liệu.
 *   2) Triển khai > Quản lý bản triển khai > Sửa (bút chì) > Phiên bản: Mới > Triển khai
 *      (Thực thi với tư cách: Tôi; Ai có quyền truy cập: Bất kỳ ai). Giữ nguyên URL /exec cũ.
 *   3) Mở nhap-du-lieu.html, nhập mật khẩu, bấm "Cập nhật danh sách học sinh".
 *      Apps Script ghi sheet "HocSinh" VÀ tự đồng bộ sang Firebase (tn_roster) – không cần mở luật Firestore.
 *      (Cần tệp appsscript.json trong dự án Apps Script có quyền datastore – xem appsscript.json cạnh tệp này.)
 *   Sửa tay sheet "HocSinh" xong? Chạy hàm dongBoFirebase() trong trình soạn Apps Script để đẩy sang Firebase.
 */
const TEN_SHEET = 'KetQua';
const COT = ['Thời gian', 'Họ tên', 'Lớp', 'Cấp độ', 'Bài', 'Chế độ', 'Điểm', 'Tổng câu', '%', 'Điểm TN (/5)', 'Thời gian làm (giây)'];
const SH_BANK = 'NganHang', SH_DE = 'DeThi_HK1', SH_HS = 'HocSinh';
const FB_PROJECT = 'datapp2'; // mã dự án Firebase
const O_MAX = 45000; // mỗi ô Google Sheet chứa tối đa 50.000 kí tự

function caiMatKhau() {
  const MAT_KHAU_MOI = 'doi-mat-khau-nay';
  PropertiesService.getScriptProperties().setProperty('ADMIN_KEY', MAT_KHAU_MOI);
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheetOf_(name, header) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); if (header) { sh.appendRow(header); sh.setFrozenRows(1); } }
  return sh;
}
function sheet_() {
  const sh = sheetOf_(TEN_SHEET, COT);
  if (sh.getLastColumn() < COT.length) sh.getRange(1, 1, 1, COT.length).setValues([COT]); // thêm cột mới cho sheet cũ
  return sh;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  try {
    const h = JSON.parse(e.postData.contents);
    if (h.action === 'import') return json_(import_(h));
    if (h.action === 'practice') return json_(practice_(h));
    if (h.action === 'upload') return json_(upload_(h));
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    sheet_().appendRow([new Date(), String(h.name || '').slice(0, 60), h.cls || '', h.lv || '', h.title || '', h.mode || '',
      Number(h.score) || 0, Number(h.total) || 0, Number(h.pct) || 0,
      h.pts == null ? '' : Number(h.pts), h.secs == null ? '' : Number(h.secs)]);
    lock.releaseLock();
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// ===== Bài thực hành: chữ học sinh gõ (sheet "ThucHanh") + tệp đính kèm (thư mục Drive) =====
const SH_TH = 'ThucHanh', THU_MUC = 'Tin học Nhí - Bài thực hành';
const DUOI_TEP = /\.(docx?|pptx?|ppsx?|xlsx?|odt|odp|ods|rtf|txt)$/i, TEP_MAX = 4 * 1024 * 1024;
const s_ = (x, n) => String(x == null ? '' : x).slice(0, n);
function practice_(h) {
  const head = ['Thời gian', 'Họ tên', 'Lớp', 'Khối', 'Bài', 'Câu', 'Đề', 'Nội dung', 'Bài làm', 'Độ chính xác (%)', 'Tệp đính kèm',
    'Điểm máy chấm', 'Trên số điểm máy chấm (/5)', 'Số lần cố dán bài'];
  const sh = sheetOf_(SH_TH, head);
  if (sh.getLastColumn() < head.length) sh.getRange(1, 1, 1, head.length).setValues([head]); // sheet cũ: thêm cột mới
  const n_ = v => v === '' || v == null || isNaN(Number(v)) ? '' : Number(v);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const now = new Date();
    const rows = (h.answers || []).slice(0, 10).map(a => [now, s_(h.name, 60), s_(h.cls, 10), s_(h.lv, 20), s_(h.title, 200),
      Number(a.cau) || '', s_(a.de, 5), s_(a.bai, 100), s_(a.text, 4000), n_(a.acc), s_(a.files, 500), n_(a.diem), n_(a.diemMay), n_(a.dan)]);
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function folder_(parent, name) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : (parent ? parent.createFolder(name) : DriveApp.createFolder(name));
}
function upload_(h) {
  const ten = s_(h.fileName, 120).replace(/[\\/:*?"<>|]/g, '_');
  if (!DUOI_TEP.test(ten)) return { ok: false, error: 'Chỉ nhận tệp Word, PowerPoint, Excel.' };
  const bytes = Utilities.base64Decode(String(h.data || ''));
  if (!bytes.length || bytes.length > TEP_MAX) return { ok: false, error: 'Tệp rỗng hoặc lớn hơn 4MB.' };
  const lop = s_(h.cls, 10).replace(/[^\w.]/g, '') || 'Khac';
  const dir = folder_(folder_(null, THU_MUC), 'Lớp ' + lop);
  const f = dir.createFile(Utilities.newBlob(bytes, s_(h.mime, 100) || 'application/octet-stream',
    s_(h.name, 60) + ' - ' + lop + ' - Câu ' + (Number(h.cau) || '') + ' - ' + ten));
  return { ok: true, url: f.getUrl() };
}

// ===== Nạp dữ liệu từ nhap-du-lieu.html (cần mật khẩu) =====
function import_(h) {
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || h.key !== key) return { ok: false, error: 'Sai mật khẩu nạp dữ liệu (chạy caiMatKhau() trong Apps Script).' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const out = {};
    if (h.levels) {
      // NganHang: mỗi dòng một bộ câu hỏi, JSON chia nhỏ qua nhiều cột
      const sh = sheetOf_(SH_BANK, ['Mã', 'Tên', 'Phiên bản', 'Số câu', 'Dữ liệu (JSON, nhiều cột)']);
      const old = sh.getDataRange().getValues();
      Object.keys(h.levels).forEach(lv => {
        const L = h.levels[lv], s = JSON.stringify({ groups: L.groups, questions: L.questions });
        const parts = []; for (let i = 0; i < s.length; i += O_MAX) parts.push(s.slice(i, i + O_MAX));
        const row = [lv, L.name || lv, h.version || '', Object.keys(L.questions).length].concat(parts);
        let r = old.findIndex((x, i) => i > 0 && x[0] === lv) + 1;
        if (!r) { sh.appendRow(row); }
        else { sh.getRange(r, 1, 1, sh.getMaxColumns()).clearContent(); sh.getRange(r, 1, 1, row.length).setValues([row]); }
      });
      out.levels = Object.keys(h.levels).length;
      // DeThi_HK1: bảng dễ đọc cho thầy cô
      const rows = [['Khối', 'Đề', 'Câu', 'Câu hỏi', 'A', 'B', 'C', 'D', 'Đáp án', 'Giải thích']];
      Object.keys(h.levels).filter(lv => lv.indexOf('HK1_') === 0).forEach(lv => {
        const L = h.levels[lv];
        L.groups.filter(g => g.kind === 'test').forEach(g => g.qids.forEach((id, i) => {
          const q = L.questions[id], o = q.options || [];
          rows.push([lv.replace('HK1_K', ''), g.exam ? g.exam.de : g.title, i + 1, q.question, o[0] || '', o[1] || '', o[2] || '', o[3] || '',
            'ABCD'.charAt(o.indexOf(q.correct[0])), q.explanation || '']);
        }));
      });
      if (rows.length > 1) {
        const d = sheetOf_(SH_DE); d.clear();
        d.getRange(1, 1, rows.length, rows[0].length).setValues(rows); d.setFrozenRows(1);
      }
    }
    if (h.roster) {
      const roster = cleanRoster_(h.roster);
      writeRoster_(roster);
      out.students = Object.keys(roster).reduce((a, c) => a + roster[c].length, 0);
      out.classes = Object.keys(roster).length;
      out.firebase = syncFirestore_(roster);
    }
    return Object.assign({ ok: true }, out);
  } finally { lock.releaseLock(); }
}

// ===== Danh sách học sinh: sheet "HocSinh" + Firebase tn_roster (CHỈ họ tên + lớp) =====
function cleanRoster_(r) {
  const out = {};
  Object.keys(r || {}).forEach(c => {
    const cls = String(c).trim();
    if (!/^\d\.\d{1,2}$/.test(cls) || !Array.isArray(r[c])) return;
    // không nhận chuỗi có dãy số dài (mã định danh, SĐT) hay ngày sinh
    out[cls] = r[c].map(n => String(n).replace(/\s+/g, ' ').trim().slice(0, 60)).filter(n => n && !/\d{5,}|\d\/\d/.test(n));
  });
  return out;
}
function writeRoster_(roster) {
  const sh = sheetOf_(SH_HS); sh.clear();
  const rows = [['Lớp', 'STT', 'Họ tên']];
  Object.keys(roster).forEach(c => roster[c].forEach((n, i) => rows.push([c, i + 1, n])));
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@'); // giữ "3.10" là chữ, không thành số 3.1
  sh.getRange(1, 1, rows.length, 3).setValues(rows); sh.setFrozenRows(1);
}
function readRoster_() {
  const sh = ss_().getSheetByName(SH_HS); const out = {};
  if (!sh) return out;
  sh.getDataRange().getDisplayValues().slice(1).forEach(r => {
    const c = String(r[0]).trim(); if (!c || !r[2]) return;
    (out[c] = out[c] || []).push([Number(r[1]) || 0, String(r[2])]);
  });
  Object.keys(out).forEach(c => { out[c] = out[c].sort((a, b) => a[0] - b[0]).map(x => x[1]); });
  return out;
}
// Ghi tn_roster bằng quyền của chủ Apps Script (không phụ thuộc luật Firestore). Xoá lớp không còn trong danh sách.
function syncFirestore_(roster) {
  try {
    const base = 'https://firestore.googleapis.com/v1/projects/' + FB_PROJECT + '/databases/(default)/documents/tn_roster';
    const head = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    const now = new Date().toISOString(), reqs = [];
    Object.keys(roster).forEach(c => reqs.push({
      url: base + '/' + encodeURIComponent(c), method: 'patch', contentType: 'application/json', headers: head, muteHttpExceptions: true,
      payload: JSON.stringify({ fields: { names: { arrayValue: { values: roster[c].map(n => ({ stringValue: n })) } }, updated: { stringValue: now } } })
    }));
    const list = JSON.parse(UrlFetchApp.fetch(base + '?pageSize=300&mask.fieldPaths=updated', { headers: head, muteHttpExceptions: true }).getContentText() || '{}');
    (list.documents || []).map(d => decodeURIComponent(d.name.split('/').pop())).filter(c => !roster[c])
      .forEach(c => reqs.push({ url: base + '/' + encodeURIComponent(c), method: 'delete', headers: head, muteHttpExceptions: true }));
    const bad = UrlFetchApp.fetchAll(reqs).map((r, i) => r.getResponseCode() < 300 ? '' : reqs[i].url.split('/').pop() + ': ' + r.getContentText().slice(0, 120)).filter(String);
    return bad.length ? 'Lỗi ' + bad.length + ' lớp – ' + bad[0] : 'Đã đồng bộ ' + Object.keys(roster).length + ' lớp';
  } catch (err) { return 'Chưa đồng bộ được: ' + err; }
}
// Chạy tay trong trình soạn Apps Script sau khi sửa sheet "HocSinh".
function dongBoFirebase() { Logger.log(syncFirestore_(readRoster_())); }

// ===== Đọc =====
// ?action=top[&cls=3.1]   -> 8 bạn có điểm trung bình cao nhất (lọc theo lớp nếu có)
// ?action=roster&cls=3.1  -> { names: [...] }     ?action=roster -> { classes, roster } (mọi lớp)
// ?action=bank&lv=HK1_K3  -> { version, groups, questions }
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'roster') {
    const all = readRoster_();
    return json_(p.cls ? { names: all[p.cls] || [] } : { classes: Object.keys(all), roster: all });
  }
  if (p.action === 'bank') {
    const sh = ss_().getSheetByName(SH_BANK); if (!sh) return json_({});
    const r = sh.getDataRange().getValues().find((x, i) => i > 0 && x[0] === p.lv);
    if (!r) return json_({});
    const d = JSON.parse(r.slice(4).filter(String).join(''));
    return json_({ version: r[2], groups: d.groups, questions: d.questions });
  }
  const rows = sheet_().getDataRange().getValues().slice(1).filter(r => !p.cls || String(r[2]) === p.cls);
  const g = {};
  rows.forEach(r => {
    const k = String(r[1]).trim().toLowerCase() + '|' + r[2];
    g[k] = g[k] || { name: r[1], cls: r[2], sum: 0, count: 0 };
    g[k].sum += Number(r[8]) || 0; g[k].count++;
  });
  const top = Object.values(g).map(x => ({ name: x.name, cls: x.cls, count: x.count, avg: Math.round(x.sum / x.count) }))
    .sort((a, b) => b.avg - a.avg || b.count - a.count).slice(0, 8);
  return json_({ top });
}
