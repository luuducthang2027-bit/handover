// ===== BÁO CÁO BIÊN BẢN – API cho trang quản lý (GitHub: handover) =====
// Đoạn này nằm cuối Code.gs của dự án Apps Script "inbiên bản". Không đụng phần in biên bản ở trên.
// Quyền lấy từ tab BaoCao_MaXem, cột D "Vai trò":
//   Admin   : xem, xác nhận, xóa, khôi phục
//   Kế toán : xem, xác nhận đã xuất hệ thống chưa
//   Xem     : chỉ xem (để trống cũng là Xem)
// Không trả về số ID và số điện thoại của bất kỳ ai.
const BC_TAB = 'BaoCao_MaXem', BC_XN = 'BaoCao_XacNhan', BC_XOA = 'BienBan_DaXoa', BC_COT = 27;
const BC_XN_COT = ['Số BB', 'Lưu lúc (BB)', 'Trạng thái', 'Số phiếu hệ thống', 'Ghi chú', 'Người xác nhận', 'Thời gian'];

// Chạy 1 lần (chạy lại không mất mã cũ): tạo tab mã xem, cột Vai trò và mã cho Kế toán
function taoTabMaXem() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(BC_TAB);
  if (!s) {
    s = ss.insertSheet(BC_TAB, ss.getNumSheets());
    bc_ghi_(s, 1, [['Tên người xem', 'Mã xem (ít nhất 8 ký tự)', 'Trạng thái (Mở / Khóa)', ''], ['Quản lý', bc_maMoi_(), 'Mở', '']]);
  }
  if (!s.getRange(1, 4).getDisplayValue()) {
    s.getRange(1, 4).setValue('Vai trò (Admin / Kế toán / Xem)');
    s.getRange(2, 4).setValue('Admin');
    bc_ghi_(s, s.getLastRow() + 1, [['Kế toán', bc_maMoi_(), 'Mở', 'Kế toán']]);
  }
  s.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#fde3d3');
  s.setFrozenRows(1); s.autoResizeColumns(1, 4);
}
function bc_maMoi_() {
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  return Utilities.getUuid().replace(/-/g, '').match(/../g).slice(0, 10).map(h => abc[parseInt(h, 16) % abc.length]).join('');
}
function bc_ghi_(s, dong, v) { const g = s.getRange(dong, 1, v.length, v[0].length); g.setNumberFormat('@'); g.setValues(v); }
function bc_tab_(ten, cot) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(ten);
  if (!s) { s = ss.insertSheet(ten, ss.getNumSheets()); bc_ghi_(s, 1, [cot]); s.getRange(1, 1, 1, cot.length).setFontWeight('bold').setBackground('#fde3d3'); s.setFrozenRows(1); }
  return s;
}
function bc_doc_(ten) { const s = SpreadsheetApp.getActive().getSheetByName(ten); return s && s.getLastRow() > 0 ? s.getDataRange().getDisplayValues() : []; }

function doPost(e) {
  let out;
  try {
    const d = JSON.parse(e.postData.contents), ai = bc_kiemTraMa_(String(d.ma || '').trim());
    if (!ai) { Utilities.sleep(1500); out = { ok: false, loi: 'MA_SAI' }; }
    else out = bc_lam_(ai, d);
  } catch (err) { out = { ok: false, loi: 'LOI_HE_THONG' }; console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function bc_lam_(ai, d) {
  const viec = String(d.viec || 'doc'), bang = { doc: 1, xacNhan: 2, thungRac: 3, xoa: 3, khoiPhuc: 3 };
  const can = Object.prototype.hasOwnProperty.call(bang, viec) ? bang[viec] : 0;
  if (!can) return { ok: false, loi: 'VIEC_SAI' };
  if (ai.cap < can) return { ok: false, loi: 'KHONG_QUYEN' };
  const chu = (x, n) => String(x === null || x === undefined ? '' : x).trim().slice(0, n);
  const nguoi = ai.ten + (d.ai && chu(d.ai, 60) !== ai.ten ? ' (' + chu(d.ai, 60) + ')' : '');
  if (viec === 'doc') return {
    ok: true, ten: ai.ten, vaiTro: ['', 'xem', 'ketoan', 'admin'][ai.cap], luc: new Date().toISOString(), bienBan: bc_lay_(),
    xacNhan: bc_doc_(BC_XN).slice(1).map(r => r.slice(0, 7))
  };
  if (viec === 'thungRac') return { ok: true, daXoa: bc_rac_() };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);   // dùng chung khóa với app in biên bản
  try {
    if (viec === 'xacNhan') return bc_xacNhan_(d, nguoi, chu);
    const ds = (d.ds || []).slice(0, 400).map(x => chu(x.so, 10) + '|' + chu(x.luc, 40));
    if (!ds.length) return { ok: false, loi: 'THIEU' };
    return viec === 'xoa' ? bc_xoa_(ds, nguoi, chu(d.lyDo, 300)) : bc_khoiPhuc_(ds);
  } finally { lock.releaseLock(); }
}

function bc_xacNhan_(d, nguoi, chu) {
  const so = chu(d.so, 10), luc = chu(d.luc, 40), tt = ['da', 'chua', 'sai', ''].indexOf(d.tt) >= 0 ? d.tt : null;
  if (!so || tt === null) return { ok: false, loi: 'THIEU' };
  if (!bc_doc_('BienBan').some(r => r[0] === so && r[1] === luc)) return { ok: false, loi: 'KHONG_THAY' };
  const s = bc_tab_(BC_XN, BC_XN_COT), v = bc_doc_(BC_XN), i = v.findIndex((r, j) => j > 0 && r[0] === so);
  const r = [so, luc, tt, chu(d.phieu, 120), chu(d.gc, 300), nguoi, new Date().toISOString()];
  bc_ghi_(s, i > 0 ? i + 1 : s.getLastRow() + 1, [r]);
  return { ok: true, dong: r };
}

// Xóa = chép sang tab BienBan_DaXoa trước, rồi mới xóa khỏi BienBan
function bc_xoa_(ds, nguoi, lyDo) {
  const s = SpreadsheetApp.getActive().getSheetByName('BienBan'), v = bc_doc_('BienBan'), can = new Set(ds), dong = [], luu = [];
  const bay = new Date().toISOString();
  v.forEach((r, i) => { if (i && can.has(r[0] + '|' + r[1])) { dong.push(i + 1); luu.push([bay, nguoi, lyDo].concat(bc_du_(r))); } });
  if (!dong.length) return { ok: false, loi: 'KHONG_THAY' };
  const x = bc_tab_(BC_XOA, ['Xóa lúc', 'Người xóa', 'Lý do'].concat(bc_du_(v[0])));
  bc_ghi_(x, x.getLastRow() + 1, luu);
  SpreadsheetApp.flush();
  bc_xoaDong_(s, dong);
  return { ok: true, soDong: dong.length };
}
function bc_khoiPhuc_(ds) {
  const x = SpreadsheetApp.getActive().getSheetByName(BC_XOA), v = bc_doc_(BC_XOA), can = new Set(ds), dong = [], tra = [];
  const co = new Set(bc_doc_('BienBan').map(r => r[0]));
  v.forEach((r, i) => { if (i && can.has(r[3] + '|' + r[4])) { dong.push(i + 1); tra.push(r.slice(3, 3 + BC_COT)); } });
  if (!dong.length) return { ok: false, loi: 'KHONG_THAY' };
  if (tra.some(r => co.has(r[0]))) return { ok: false, loi: 'SO_DA_CO' };
  const s = SpreadsheetApp.getActive().getSheetByName('BienBan');
  bc_ghi_(s, s.getLastRow() + 1, tra);
  SpreadsheetApp.flush();
  bc_xoaDong_(x, dong);
  return { ok: true, soDong: dong.length };
}
function bc_du_(r) { r = r.slice(0, BC_COT); while (r.length < BC_COT) r.push(''); return r; }
function bc_xoaDong_(s, dong) {   // xóa từ dưới lên, gộp các dòng liền nhau
  for (let i = dong.length - 1; i >= 0;) { let j = i; while (j > 0 && dong[j - 1] === dong[j] - 1) j--; s.deleteRows(dong[j], i - j + 1); i = j - 1; }
}
function bc_rac_() {
  const m = new Map();
  bc_doc_(BC_XOA).slice(1).forEach(r => {
    const k = r[3] + '|' + r[4];
    if (!m.has(k)) m.set(k, { luc: r[0], ai: r[1], lyDo: r[2], so: r[3], lucBB: r[4], ngay: r[5], giao: r[8], nhan: r[18], dong: 0, hang: r[24] });
    m.get(k).dong++;
  });
  return [...m.values()].reverse().slice(0, 1000);
}

// Chạy thử trong trình soạn thảo: chỉ đếm, không hiện dữ liệu
function thuBaoCao() {
  const b = bc_lay_(), m = bc_doc_(BC_TAB).slice(1).map(r => r[0] + ': ' + r[3]);
  console.log('So bien ban: ' + b.length + ', dong hang: ' + b.reduce((s, x) => s + x.hang.length, 0) + ' | quyen: ' + m.join(', '));
}

function bc_lay_() { return bc_gom_(bc_doc_('BienBan'), bc_doc_('BenNhan').concat(bc_doc_('BenGiao'))); }

function bc_kiemTraMa_(ma) {
  if (ma.length < 8) return null;
  const r = bc_doc_(BC_TAB).slice(1).find(r => r[1].trim() === ma && !/kh[oó]a/i.test(r[2]));
  if (!r) return null;
  const v = String(r[3] || '');
  return { ten: r[0] || 'Người xem', cap: /admin/i.test(v) ? 3 : /k[ếeê]\s*to[áa]n/i.test(v) ? 2 : 1 };
}

// Gom các dòng hàng thành từng biên bản, tự chỉnh các dòng cũ bị lệch cột (trước khi có cột Store)
function bc_gom_(rows, nguoi) {
  const theoId = {};
  nguoi.forEach(r => { if (r[3] && r[3] !== 'ID number') theoId[r[3]] = r[0]; });
  const so = x => /^\d+(\.0+)?$/.test(x), m = new Map();
  rows.slice(1).forEach(r => {
    if (!r.some(x => x !== '')) return;
    if (so(r[19]) && !so(r[20])) r = r.slice(0, 4).concat([''], r.slice(4, 26));
    const k = r[0] + '|' + r[1];
    if (!m.has(k)) m.set(k, {
      so: r[0], luc: r[1], ngay: r[2], dc: r[3], kho: r[4],
      giao: theoId[r[8]] || r[5], bpGiao: r[6], vc: r[10], xe: r[11],
      nhan: theoId[r[18]] || r[15], bpNhan: r[16], cvNhan: r[17], hang: []
    });
    m.get(k).hang.push([r[21], r[22], r[23], r[24], r[25], r[26] || '']);
  });
  return [...m.values()];
}
