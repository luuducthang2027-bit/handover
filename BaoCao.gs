// ===== BÁO CÁO BIÊN BẢN – API cho trang quản lý (GitHub: handover) =====
// Đoạn này nằm cuối Code.gs của dự án Apps Script "inbiên bản". Không đụng phần in biên bản ở trên.
// Quyền lấy từ tab BaoCao_MaXem, cột D "Vai trò":
//   Admin     : toàn quyền, gồm xóa và khôi phục
//   Kế toán   : xem, import tổng xuất, xác nhận lần 2
//   Nhân viên : xem, xác nhận lần 1 biên bản do CHÍNH MÌNH xuất (cột A phải là tên người xuất trên biên bản)
//   Xem       : chỉ xem (để trống cũng là Xem)
// Không trả về số ID và số điện thoại của bất kỳ ai.
const BC_TAB = 'BaoCao_MaXem', BC_XN = 'BaoCao_XacNhan', BC_XOA = 'BienBan_DaXoa', BC_TX = 'BaoCao_TongXuat', BC_COT = 27;
const BC_XN_COT = ['Số BB', 'Lưu lúc (BB)', 'Trạng thái', 'Số phiếu hệ thống', 'Ghi chú NV', 'NV xác nhận', 'Lúc NV', 'Ghi chú KT', 'Kế toán xác nhận', 'Lúc KT'];
const BC_TX_COT = ['Phiếu', 'Ngày', 'Kho xuất', 'Chi nhánh', 'Nơi nhận', 'Số DC', 'Biển số', 'Tài xế', 'Mã hàng', 'Tên hàng', 'Đơn vị', 'Số lượng', 'File', 'Nhập lúc', 'Người nhập'];
const BC_QUYEN = {
  doc: ['xem', 'nhanvien', 'ketoan', 'admin'], tongXuat: ['xem', 'nhanvien', 'ketoan', 'admin'],
  nvXacNhan: ['nhanvien', 'admin'], ktXacNhan: ['ketoan', 'admin'], nhapTX: ['ketoan', 'admin'],
  thungRac: ['admin'], xoa: ['admin'], khoiPhuc: ['admin']
};

// Chạy 1 lần (chạy lại không mất mã cũ): tạo tab mã xem, cột Vai trò và mã cho Kế toán
function taoTabMaXem() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(BC_TAB);
  if (!s) {
    s = ss.insertSheet(BC_TAB, ss.getNumSheets());
    bc_ghi_(s, 1, [['Tên người xem', 'Mã xem (ít nhất 8 ký tự)', 'Trạng thái (Mở / Khóa)', ''], ['Quản lý', bc_maMoi_(), 'Mở', '']]);
  }
  if (!s.getRange(1, 4).getDisplayValue()) {
    s.getRange(2, 4).setValue('Admin');
    bc_ghi_(s, s.getLastRow() + 1, [['Kế toán', bc_maMoi_(), 'Mở', 'Kế toán']]);
  }
  s.getRange(1, 4).setValue('Vai trò (Admin / Kế toán / Nhân viên / Xem)');
  // mỗi người từng xuất biên bản có một mã Nhân viên
  const co = new Set(s.getDataRange().getDisplayValues().map(r => bc_khoa_(r[0]))), them = [];
  bc_lay_().forEach(b => { const k = bc_khoa_(b.giao); if (k && !co.has(k)) { co.add(k); them.push([b.giao.trim(), bc_maMoi_(), 'Mở', 'Nhân viên']); } });
  if (them.length) bc_ghi_(s, s.getLastRow() + 1, them);
  s.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#fde3d3');
  s.setFrozenRows(1); s.autoResizeColumns(1, 4);
}
function bc_maMoi_() {
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  return Utilities.getUuid().replace(/-/g, '').match(/../g).slice(0, 10).map(h => abc[parseInt(h, 16) % abc.length]).join('');
}
function bc_ghi_(s, dong, v) {
  const r = dong + v.length - 1 - s.getMaxRows(), c = v[0].length - s.getMaxColumns();   // thiếu dòng/cột thì nới bảng trước
  if (r > 0) s.insertRowsAfter(s.getMaxRows(), r);
  if (c > 0) s.insertColumnsAfter(s.getMaxColumns(), c);
  const g = s.getRange(dong, 1, v.length, v[0].length); g.setNumberFormat('@'); g.setValues(v);
}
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
  const viec = String(d.viec || 'doc');
  if (!Object.prototype.hasOwnProperty.call(BC_QUYEN, viec)) return { ok: false, loi: 'VIEC_SAI' };
  if (BC_QUYEN[viec].indexOf(ai.vaiTro) < 0) return { ok: false, loi: 'KHONG_QUYEN' };
  const nguoi = ai.ten + (d.ai && bc_chu_(d.ai, 60) !== ai.ten ? ' (' + bc_chu_(d.ai, 60) + ')' : '');
  if (viec === 'doc') return {
    ok: true, ten: ai.ten, vaiTro: ai.vaiTro, luc: new Date().toISOString(), bienBan: bc_lay_(),
    xacNhan: bc_doc_(BC_XN).slice(1).map(r => r.slice(0, 10))
  };
  if (viec === 'tongXuat') return bc_docTX_();
  if (viec === 'thungRac') return { ok: true, daXoa: bc_rac_() };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);   // dùng chung khóa với app in biên bản
  try {
    if (viec === 'nhapTX') return bc_nhapTX_(d, nguoi);
    if (viec === 'nvXacNhan' || viec === 'ktXacNhan') return bc_xacNhan_(viec, d, ai, nguoi);
    const ds = (d.ds || []).slice(0, 400).map(x => bc_chu_(x.so, 10) + '|' + bc_chu_(x.luc, 40));
    if (!ds.length) return { ok: false, loi: 'THIEU' };
    return viec === 'xoa' ? bc_xoa_(ds, nguoi, bc_chu_(d.lyDo, 300)) : bc_khoiPhuc_(ds);
  } finally { lock.releaseLock(); }
}
function bc_chu_(x, n) { return String(x === null || x === undefined ? '' : x).trim().slice(0, n); }
function bc_khoa_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').split(/[^a-z0-9]+/).filter(String).sort().join(' '); }

// Lần 1: nhân viên xuất (nv = đã đối chiếu đúng, chua = chưa xuất hệ thống). Lần 2: kế toán (da = đúng, sai = trả lại nhân viên)
function bc_xacNhan_(viec, d, ai, nguoi) {
  const so = bc_chu_(d.so, 10), luc = bc_chu_(d.luc, 40), tt = String(d.tt || ''), nv = viec === 'nvXacNhan';
  if (!so || (nv ? ['nv', 'chua'] : ['da', 'sai']).indexOf(tt) < 0) return { ok: false, loi: 'THIEU' };
  const b = bc_lay_().find(x => x.so === so && x.luc === luc);
  if (!b) return { ok: false, loi: 'KHONG_THAY' };
  if (nv && ai.vaiTro === 'nhanvien' && bc_khoa_(b.giao) !== bc_khoa_(ai.ten)) return { ok: false, loi: 'KHONG_PHAI_BB_MINH' };
  const v = bc_doc_(BC_XN), i = v.findIndex((r, j) => j > 0 && r[0] === so), cu = i > 0 && v[i][1] === luc ? v[i] : null, bay = new Date().toISOString();
  const phieu = bc_chu_(d.phieu, 300), gc = bc_chu_(d.gc, 300);
  let r;
  if (nv) {
    if (cu && cu[2] === 'da' && ai.vaiTro !== 'admin') return { ok: false, loi: 'DA_KHOA' };
    if (tt === 'nv' && !phieu) return { ok: false, loi: 'THIEU_PHIEU' };
    r = [so, luc, tt, phieu, gc, nguoi, bay, '', '', ''];
  } else {
    if (!cu || ['nv', 'da', 'sai'].indexOf(cu[2]) < 0) return { ok: false, loi: 'CHUA_NV' };
    if (tt === 'sai' && !gc) return { ok: false, loi: 'THIEU_LY_DO' };
    r = [so, luc, tt, phieu || cu[3], cu[4], cu[5], cu[6], gc, nguoi, bay];
  }
  const s = bc_tab_(BC_XN, BC_XN_COT);
  bc_ghi_(s, i > 0 ? i + 1 : s.getLastRow() + 1, [r]);
  return { ok: true, dong: r };
}

// Import tổng xuất: phiếu có trong file mới thay phiếu cùng số, phiếu khác giữ nguyên
function bc_nhapTX_(d, nguoi) {
  const bay = new Date().toISOString(), file = bc_chu_(d.file, 120), moi = [], co = new Set();
  (d.ds || []).slice(0, 8000).forEach(p => {
    const px = bc_chu_(p.px, 60);
    if (!px || !/^\d{4}-\d\d-\d\d$/.test(p.ngay) || co.has(px)) return;
    co.add(px);
    (p.hang || []).slice(0, 500).forEach(h => moi.push([px, p.ngay, bc_chu_(p.kho, 80), bc_chu_(p.cn, 6), bc_chu_(p.to, 80), (p.dc || []).slice(0, 8).map(x => bc_chu_(x, 10)).join(' '),
      bc_chu_(p.xe, 12), bc_chu_(p.tx, 60), bc_chu_(h[0], 20), bc_chu_(h[1], 160), bc_chu_(h[2], 30), bc_chu_(h[3], 20), file, bay, nguoi]));
  });
  if (!moi.length || moi.length > 40000) return { ok: false, loi: 'THIEU' };
  const s = bc_tab_(BC_TX, BC_TX_COT), giu = bc_doc_(BC_TX).slice(1).filter(r => r[0] && !co.has(r[0])), v = giu.concat(moi), n = s.getLastRow();
  bc_ghi_(s, 2, v);
  if (n > v.length + 1) s.deleteRows(v.length + 2, n - v.length - 1);
  return { ok: true, phieu: co.size, dong: moi.length, giu: new Set(giu.map(r => r[0])).size };
}
function bc_docTX_() {
  const m = new Map(), f = new Map();
  bc_doc_(BC_TX).slice(1).forEach(r => {
    if (!m.has(r[0])) m.set(r[0], { px: r[0], ngay: r[1], kho: r[2], cn: r[3], to: r[4], dc: r[5] ? r[5].split(' ') : [], xe: r[6], tx: r[7], hang: [] });
    m.get(r[0]).hang.push([r[8], r[9], r[10], Number(r[11]) || 0]);
    f.set(r[12] + '|' + r[13], [r[12], r[13], r[14]]);
  });
  return { ok: true, ds: [...m.values()], file: [...f.values()] };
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
  const v = bc_khoaVT_(r[3]);
  return { ten: r[0].trim() || 'Người xem', vaiTro: v === 'admin' ? 'admin' : v === 'ketoan' ? 'ketoan' : v === 'nhanvien' ? 'nhanvien' : 'xem' };
}

function bc_khoaVT_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f\s]/g, ''); }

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
