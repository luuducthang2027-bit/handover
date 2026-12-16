// ===== BÁO CÁO BIÊN BẢN – API cho trang quản lý (GitHub: handover) =====
// Đoạn này nằm cuối Code.gs của dự án Apps Script "inbiên bản". Không đụng phần in biên bản ở trên.
// Đăng nhập bằng tài khoản + mật khẩu. Admin tạo tài khoản ngay trong app (tab Tài khoản), lưu ở tab BaoCao_TaiKhoan;
// mật khẩu chỉ lưu dạng băm có muối, không ai đọc lại được.
//   Admin     : toàn quyền, gồm tạo tài khoản, xóa và khôi phục
//   Kế toán   : xem, import tổng xuất, xác nhận lần 2
//   Nhân viên : xem, xác nhận lần 1 biên bản do CHÍNH MÌNH xuất (cột "Người xuất" trùng tên trên biên bản)
//   Xem       : chỉ xem
// Không trả về số ID và số điện thoại của bất kỳ ai.
const BC_TAB = 'BaoCao_MaXem', BC_XN = 'BaoCao_XacNhan', BC_XOA = 'BienBan_DaXoa', BC_TX = 'BaoCao_TongXuat', BC_TK = 'BaoCao_TaiKhoan', BC_PH = 'BaoCao_Phien', BC_COT = 27;
const BC_XN_COT = ['Số BB', 'Lưu lúc (BB)', 'Trạng thái', 'Số phiếu hệ thống', 'Ghi chú NV', 'NV xác nhận', 'Lúc NV', 'Ghi chú KT', 'Kế toán xác nhận', 'Lúc KT'];
const BC_TX_COT = ['Phiếu', 'Ngày', 'Kho xuất', 'Chi nhánh', 'Nơi nhận', 'Số DC', 'Biển số', 'Tài xế', 'Mã hàng', 'Tên hàng', 'Đơn vị', 'Số lượng', 'File', 'Nhập lúc', 'Người nhập'];
const BC_TK_COT = ['Tên đăng nhập', 'Tên hiển thị', 'Vai trò', 'Người xuất', 'Trạng thái', 'Muối', 'Mật khẩu (đã băm)', 'Tạo lúc', 'Đăng nhập cuối'];
const BC_VT = ['admin', 'ketoan', 'nhanvien', 'xem'], BC_PHIEN_NGAY = 60;
const BC_QUYEN = {
  dangXuat: BC_VT, doiMK: BC_VT, dsTaiKhoan: ['admin'], luuTaiKhoan: ['admin'], xoaTaiKhoan: ['admin'],
  doc: ['xem', 'nhanvien', 'ketoan', 'admin'], tongXuat: ['xem', 'nhanvien', 'ketoan', 'admin'],
  nvXacNhan: ['nhanvien', 'admin'], ktXacNhan: ['ketoan', 'admin'], nhapTX: ['ketoan', 'admin'],
  thungRac: ['admin'], xoa: ['admin'], khoiPhuc: ['admin']
};

// Chạy 1 lần: chuyển các mã xem cũ (tab BaoCao_MaXem) thành tài khoản, mật khẩu ban đầu = mã cũ.
// Tên đăng nhập được ghi vào cột E của tab BaoCao_MaXem để admin phát cho từng người.
function chuyenTaiKhoan() {
  const ss = SpreadsheetApp.getActive(), cu = ss.getSheetByName(BC_TAB);
  if (ss.getSheetByName(BC_TK) || !cu) { console.log('Da co tai khoan, khong lam gi'); return; }
  const v = bc_doc_(BC_TAB), co = new Set(), nguoiXuat = new Map(), dong = [], ten = [['Tên đăng nhập']], bay = new Date().toISOString();
  bc_lay_().forEach(b => { if (b.giao) nguoiXuat.set(bc_khoa_(b.giao), b.giao.trim()); });
  v.slice(1).forEach(r => {
    const t = r[0].trim(), ma = r[1].trim();
    if (!t || ma.length < 8) { ten.push(['']); return; }
    const w = t.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').split(/[^a-z0-9]+/).filter(String);
    let vt = bc_khoaVT_(r[3]), tk = { quanly: 'quanly', ketoan: 'ketoan' }[w.join('')] || (w.length > 1 ? w[0] + '.' + w[w.length - 1] : w[0]), n = 2;
    if (BC_VT.indexOf(vt) < 0) vt = tk === 'admin' ? 'admin' : 'xem';
    const goc = tk; while (co.has(tk)) tk = goc + n++;
    co.add(tk); ten.push([tk]);
    const muoi = Utilities.getUuid();
    dong.push([tk, t, vt, vt === 'nhanvien' ? nguoiXuat.get(bc_khoa_(t)) || t : '', /kh[oó]a/i.test(r[2]) ? 'Khóa' : 'Mở', muoi, bc_bam_(muoi, ma), bay, '']);
  });
  const s = bc_tab_(BC_TK, BC_TK_COT);
  bc_ghi_(s, 2, dong);
  const g = cu.getRange(1, 5, ten.length, 1); g.setNumberFormat('@'); g.setValues(ten);
  console.log('Da chuyen ' + dong.length + ' tai khoan: ' + dong.map(r => r[0] + ' (' + r[2] + ')').join(', '));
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
    const d = JSON.parse(e.postData.contents);
    if (d.viec === 'dangNhap') out = bc_dangNhap_(d);
    else {
      const ai = bc_phien_(String(d.the || ''));
      out = ai ? bc_lam_(ai, d) : { ok: false, loi: 'HET_PHIEN' };
    }
  } catch (err) { out = { ok: false, loi: 'LOI_HE_THONG' }; console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function bc_lam_(ai, d) {
  const viec = String(d.viec || 'doc');
  if (!Object.prototype.hasOwnProperty.call(BC_QUYEN, viec)) return { ok: false, loi: 'VIEC_SAI' };
  if (BC_QUYEN[viec].indexOf(ai.vaiTro) < 0) return { ok: false, loi: 'KHONG_QUYEN' };
  const nguoi = ai.ten + ' (' + ai.tk + ')';
  if (viec === 'doc') return {
    ok: true, ten: ai.ten, tk: ai.tk, vaiTro: ai.vaiTro, nguoiXuat: ai.nguoiXuat, luc: new Date().toISOString(), bienBan: bc_lay_(),
    xacNhan: bc_doc_(BC_XN).slice(1).map(r => r.slice(0, 10))
  };
  if (viec === 'tongXuat') return bc_docTX_();
  if (viec === 'thungRac') return { ok: true, daXoa: bc_rac_() };
  if (viec === 'dsTaiKhoan') return { ok: true, ds: bc_dsTK_() };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);   // dùng chung khóa với app in biên bản
  try {
    if (viec === 'dangXuat') { bc_boPhien_(r => r[0] === bc_bam1_(String(d.the))); return { ok: true }; }
    if (viec === 'doiMK') return bc_doiMK_(ai, d);
    if (viec === 'luuTaiKhoan') return bc_luuTK_(ai, d);
    if (viec === 'xoaTaiKhoan') return bc_xoaTK_(ai, d);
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
  if (nv && ai.vaiTro === 'nhanvien' && (!ai.nguoiXuat || bc_khoa_(b.giao) !== bc_khoa_(ai.nguoiXuat))) return { ok: false, loi: 'KHONG_PHAI_BB_MINH' };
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
  const b = bc_lay_(), m = bc_doc_(BC_TK).slice(1).map(r => r[0] + ': ' + r[2]);
  console.log('So bien ban: ' + b.length + ', dong hang: ' + b.reduce((s, x) => s + x.hang.length, 0) + ' | quyen: ' + m.join(', '));
}

function bc_lay_() { return bc_gom_(bc_doc_('BienBan'), bc_doc_('BenNhan').concat(bc_doc_('BenGiao'))); }

/* ---------- Tài khoản và phiên đăng nhập ---------- */
function bc_bam1_(x) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, x, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function bc_bam_(muoi, mk) { let h = muoi + '|' + mk; for (let i = 0; i < 300; i++) h = bc_bam1_(muoi + h); return h; }
function bc_dsTK_() {
  return bc_doc_(BC_TK).slice(1).filter(r => r[0]).map(r => ({ tk: r[0], ten: r[1], vaiTro: BC_VT.indexOf(r[2]) < 0 ? 'xem' : r[2], nguoiXuat: r[3], mo: !/kh[oó]a/i.test(r[4]), tao: r[7], cuoi: r[8] }));
}
function bc_dangNhap_(d) {
  let tk = bc_chu_(d.tk, 40).toLowerCase(); const mk = String(d.mk || '').trim().slice(0, 100);
  // liên kết AssetHome kiểu cũ: user "baocao" + mã xem
  if (tk === 'baocao') { const r = bc_doc_(BC_TAB).slice(1).find(r => r[1].trim() === mk); if (r && r[4]) tk = r[4]; }
  const c = CacheService.getScriptCache(), k = 'bc_sai_' + bc_bam1_(tk).slice(0, 40), sai = Number(c.get(k)) || 0;
  if (sai >= 8) return { ok: false, loi: 'THU_NHIEU' };
  const v = bc_doc_(BC_TK), i = v.findIndex((r, j) => j > 0 && r[0] === tk), dung = i > 0 && mk && bc_bam_(v[i][5], mk) === v[i][6];
  if (!dung) { c.put(k, String(sai + 1), 600); Utilities.sleep(800); return { ok: false, loi: 'SAI_MK' }; }
  if (/kh[oó]a/i.test(v[i][4])) return { ok: false, loi: 'BI_KHOA' };
  c.remove(k);
  const the = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''), bay = new Date(), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    bc_boPhien_(r => !(r[3] > bay.toISOString()));
    const s = bc_tab_(BC_PH, ['Thẻ (đã băm)', 'Tên đăng nhập', 'Tạo lúc', 'Hết hạn']);
    bc_ghi_(s, s.getLastRow() + 1, [[bc_bam1_(the), tk, bay.toISOString(), new Date(bay.getTime() + BC_PHIEN_NGAY * 864e5).toISOString()]]);
    SpreadsheetApp.getActive().getSheetByName(BC_TK).getRange(i + 1, 9).setValue(bay.toISOString());
  } finally { lock.releaseLock(); }
  return { ok: true, the: the };
}
function bc_phien_(the) {
  if (the.length < 40) return null;
  const h = bc_bam1_(the), p = bc_doc_(BC_PH).slice(1).find(r => r[0] === h);
  if (!p || !(p[3] > new Date().toISOString())) return null;
  const u = bc_dsTK_().find(x => x.tk === p[1]);
  return u && u.mo ? u : null;
}
function bc_boPhien_(dk) {
  const s = SpreadsheetApp.getActive().getSheetByName(BC_PH); if (!s) return;
  const dong = []; bc_doc_(BC_PH).forEach((r, i) => { if (i && dk(r)) dong.push(i + 1); });
  bc_xoaDong_(s, dong);
}
function bc_doiMK_(ai, d) {
  const v = bc_doc_(BC_TK), i = v.findIndex((r, j) => j > 0 && r[0] === ai.tk), moi = String(d.moi || '').trim();
  if (bc_bam_(v[i][5], String(d.cu || '').trim()) !== v[i][6]) { Utilities.sleep(800); return { ok: false, loi: 'SAI_MK_CU' }; }
  if (moi.length < 8 || moi.length > 100) return { ok: false, loi: 'MK_NGAN' };
  const muoi = Utilities.getUuid(), the = bc_bam1_(String(d.the));
  bc_ghi_(SpreadsheetApp.getActive().getSheetByName(BC_TK), i + 1, [v[i].slice(0, 5).concat([muoi, bc_bam_(muoi, moi)], v[i].slice(7, 9))]);
  bc_boPhien_(r => r[1] === ai.tk && r[0] !== the);   // máy khác phải đăng nhập lại
  return { ok: true };
}
function bc_luuTK_(ai, d) {
  const x = d.u || {}, tk = bc_chu_(x.tk, 40).toLowerCase(), ten = bc_chu_(x.ten, 60), vt = String(x.vaiTro), mk = String(x.mk || '').trim(), nx = vt === 'nhanvien' ? bc_chu_(x.nguoiXuat, 60) : '';
  if (!/^[a-z0-9][a-z0-9._-]{2,39}$/.test(tk) || tk === 'baocao') return { ok: false, loi: 'TEN_SAI' };
  if (!ten || BC_VT.indexOf(vt) < 0) return { ok: false, loi: 'THIEU' };
  if (vt === 'nhanvien' && !nx) return { ok: false, loi: 'THIEU_NGUOI_XUAT' };
  const s = bc_tab_(BC_TK, BC_TK_COT), v = bc_doc_(BC_TK), i = v.findIndex((r, j) => j > 0 && r[0] === tk), mo = x.mo !== false;
  if (x.moi && i > 0) return { ok: false, loi: 'DA_CO' };
  if (!x.moi && i < 0) return { ok: false, loi: 'KHONG_THAY' };
  if ((i < 0 || mk) && (mk.length < 8 || mk.length > 100)) return { ok: false, loi: 'MK_NGAN' };
  if (tk === ai.tk && (vt !== 'admin' || !mo)) return { ok: false, loi: 'TU_KHOA' };   // không tự hạ quyền hoặc tự khóa mình
  const muoi = mk ? Utilities.getUuid() : v[i][5], bam = mk ? bc_bam_(muoi, mk) : v[i][6];
  bc_ghi_(s, i > 0 ? i + 1 : s.getLastRow() + 1, [[tk, ten, vt, nx, mo ? 'Mở' : 'Khóa', muoi, bam, i > 0 ? v[i][7] : new Date().toISOString(), i > 0 ? v[i][8] : '']]);
  if (i > 0 && (mk || !mo)) { const the = bc_bam1_(String(d.the)); bc_boPhien_(r => r[1] === tk && r[0] !== the); }
  return { ok: true, ds: bc_dsTK_() };
}
function bc_xoaTK_(ai, d) {
  const tk = bc_chu_(d.tk, 40); if (tk === ai.tk) return { ok: false, loi: 'TU_KHOA' };
  const i = bc_doc_(BC_TK).findIndex((r, j) => j > 0 && r[0] === tk); if (i < 0) return { ok: false, loi: 'KHONG_THAY' };
  SpreadsheetApp.getActive().getSheetByName(BC_TK).deleteRows(i + 1, 1);
  bc_boPhien_(r => r[1] === tk);
  return { ok: true, ds: bc_dsTK_() };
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
