// ===== BÁO CÁO BIÊN BẢN – API chỉ ĐỌC cho trang quản lý (GitHub: handover) =====
// Bản lưu của đoạn mã đã dán cuối Code.gs trong dự án Apps Script “inbiên bản”. Không đụng phần in biên bản.
// Ai có "mã xem" trong tab BaoCao_MaXem (trạng thái để trống hoặc "Mở") mới lấy được dữ liệu.
// Không trả về số ID và số điện thoại của bất kỳ ai.
const BC_TAB = 'BaoCao_MaXem';

// Chạy 1 lần: tạo tab mã xem và một mã ngẫu nhiên. Chạy lại không làm mất mã cũ.
function taoTabMaXem() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(BC_TAB)) return;
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const ma = Utilities.getUuid().replace(/-/g, '').match(/../g).slice(0, 10)
    .map(h => abc[parseInt(h, 16) % abc.length]).join('');
  const s = ss.insertSheet(BC_TAB, ss.getNumSheets());
  s.getRange(1, 1, 2, 3).setNumberFormat('@')
    .setValues([['Tên người xem', 'Mã xem (ít nhất 8 ký tự)', 'Trạng thái (Mở / Khóa)'], ['Quản lý', ma, 'Mở']]);
  s.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#fde3d3');
  s.setFrozenRows(1); s.autoResizeColumns(1, 3);
}

function doPost(e) {
  let out;
  try {
    const d = JSON.parse(e.postData.contents);
    const ten = bc_kiemTraMa_(String(d.ma || '').trim());
    if (!ten) { Utilities.sleep(1500); out = { ok: false, loi: 'MA_SAI' }; }
    else out = { ok: true, ten: ten, luc: new Date().toISOString(), bienBan: bc_lay_() };
  } catch (err) { out = { ok: false, loi: 'LOI_HE_THONG' }; console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Chạy thử trong trình soạn thảo: chỉ đếm, không hiện dữ liệu
function thuBaoCao() {
  const b = bc_lay_();
  console.log('So bien ban: ' + b.length + ', dong hang: ' + b.reduce((s, x) => s + x.hang.length, 0));
}

function bc_lay_() {
  const ss = SpreadsheetApp.getActive();
  const val = n => { const s = ss.getSheetByName(n); return s && s.getLastRow() > 0 ? s.getDataRange().getDisplayValues() : []; };
  return bc_gom_(val('BienBan'), val('BenNhan').concat(val('BenGiao')));
}

function bc_kiemTraMa_(ma) {
  if (ma.length < 8) return '';
  const s = SpreadsheetApp.getActive().getSheetByName(BC_TAB);
  if (!s || s.getLastRow() < 2) return '';
  const r = s.getRange(2, 1, s.getLastRow() - 1, 3).getDisplayValues()
    .find(r => r[1].trim() === ma && !/kh[oó]a/i.test(r[2]));
  return r ? (r[0] || 'Quản lý') : '';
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
