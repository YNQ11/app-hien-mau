/**
 * APP QUẢN LÝ NGÀY HIẾN MÁU - phần máy chủ (Google Apps Script)
 *
 * - Đọc danh sách đăng ký từ sheet của BTC (chỉ đọc, không bao giờ ghi).
 * - Ghi check-in / check-out vào một Google Sheet riêng do hàm caiDat tạo ra.
 *
 * Cài lần đầu: chọn hàm "caiDat" rồi bấm Chạy, xem link và mã PIN ở Nhật ký thực thi.
 * Hàm có dấu _ ở cuối tên là hàm nội bộ, trình duyệt không gọi được.
 */

const NGUON_ID = 'DAN_ID_SHEET_DANG_KY_VAO_DAY'; // không đưa ID thật lên GitHub
const NGUON_GID = 824798102;
const MUI_GIO = 'Asia/Ho_Chi_Minh';
const GIO_PHIEN = 16; // số giờ một lần đăng nhập còn hiệu lực

const COT = [
  ['so', 'SỐ PHIẾU'], ['tt', 'TRẠNG THÁI'], ['ten', 'HỌ VÀ TÊN'], ['ns', 'NGÀY SINH'],
  ['gt', 'GIỚI TÍNH'], ['cccd', 'SỐ CCCD'], ['dv', 'ĐƠN VỊ'], ['em', 'EMAIL'],
  ['cn', 'CÂN NẶNG'], ['sl', 'SỐ LẦN ĐÃ HIẾN'], ['gn', 'LẦN HIẾN GẦN NHẤT'],
  ['nm', 'NHÓM MÁU KHAI'], ['kg', 'KHUNG GIỜ ĐĂNG KÝ'], ['nguon', 'NGUỒN ĐĂNG KÝ'],
  ['ciLuc', 'CHECK-IN LÚC'], ['ciBoi', 'CTV CHECK-IN'], ['kq', 'KẾT QUẢ'],
  ['ml', 'LƯỢNG MÁU (ML)'], ['nmx', 'NHÓM MÁU XÁC NHẬN'], ['ld', 'LÝ DO KHÔNG HIẾN'],
  ['qua', 'ĐÃ NHẬN QUÀ'], ['giay', 'ĐÃ NHẬN GIẤY HIẾN MÁU'], ['gc', 'GHI CHÚ'],
  ['coLuc', 'CHECK-OUT LÚC'], ['coBoi', 'CTV CHECK-OUT'],
  ['sua', 'SỬA SO VỚI ĐĂNG KÝ'], ['k', 'MÃ ĐĂNG KÝ (KHÔNG SỬA)']
];
const TT_VAO = 'Đã check-in', TT_RA = 'Đã check-out', TT_HUY = 'Đã hủy';
const KQ_DA = 'Đã hiến', KQ_KHONG = 'Không hiến được';
const TEN_COT_SUA = { ten: 'Họ tên', ns: 'Ngày sinh', gt: 'Giới tính', dv: 'Đơn vị', cn: 'Cân nặng' };

/* ---------- Cài đặt ---------- */

/** Chạy một lần. Chạy lại cũng không tạo trùng, chỉ in lại link. */
function caiDat() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('DỮ LIỆU NGÀY HIẾN MÁU (chỉ BTC xem)');
    ss.setSpreadsheetTimeZone(MUI_GIO);
    const s = ss.getSheets()[0].setName('Hiến máu');
    s.getRange(1, 1, 1, COT.length).setValues([COT.map(c => c[1])]).setFontWeight('bold').setBackground('#f8d7da');
    s.setFrozenRows(1);
    const n = ss.insertSheet('Nhật ký');
    n.getRange(1, 1, 1, 5).setValues([['LÚC', 'CTV', 'THAO TÁC', 'SỐ PHIẾU', 'CHI TIẾT']]).setFontWeight('bold');
    n.setFrozenRows(1);
    const c = ss.insertSheet('Cài đặt');
    c.getRange(1, 1, 3, 2).setNumberFormat('@').setValues([
      ['Mã PIN cho CTV (ít nhất 6 ký tự)', maNgauNhien_()],
      ['Tên chương trình', 'Hiến máu tình nguyện - Xuân tình nguyện 2027'],
      ['Link form đăng ký của BTC (để trống thì app tự tìm)', '']
    ]);
    c.setColumnWidth(1, 340).setColumnWidth(2, 420);
    p.setProperty('SHEET_ID', ss.getId());
  }
  if (!p.getProperty('KHOA')) p.setProperty('KHOA', Utilities.getUuid() + Utilities.getUuid());
  const ss = moDuLieu_();
  const soNguoi = docNguon_(true).length; // xin quyền và thử đọc sheet đăng ký
  console.log('Sheet dữ liệu: ' + ss.getUrl());
  console.log('Mã PIN của CTV: ' + caiDatSheet_(ss).pin);
  console.log('Đọc được ' + soNguoi + ' lượt đăng ký từ sheet của BTC.');
}

/**
 * Chạy MỘT LẦN sau khi tập dượt, trước giờ mở cửa: cất dữ liệu thử sang tab "Lưu ...",
 * làm trống hai tab chính và cấp số lại từ 001. Không chạy trong ngày hiến máu.
 */
function xoaDuLieuThu() {
  voiKhoa_(() => {
    const ss = moDuLieu_(), luc = Utilities.formatDate(new Date(), MUI_GIO, 'dd-MM HH.mm.ss');
    ['Hiến máu', 'Nhật ký'].forEach(t => {
      const s = ss.getSheetByName(t);
      if (s.getLastRow() < 2) return;
      s.copyTo(ss).setName('Lưu ' + t + ' ' + luc);
      s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
    });
    PropertiesService.getScriptProperties().setProperty('SO_CUOI', '0');
  });
  console.log('Đã cất dữ liệu thử. Số phiếu tiếp theo là 001.');
}

function maNgauNhien_() {
  const so = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 10), 16);
  return String(100000 + (so % 900000));
}

function doGet() {
  return ContentService.createTextOutput('Máy chủ app hiến máu đang chạy.');
}

/** Giao diện trên GitHub Pages gửi mọi yêu cầu vào đây. */
function doPost(e) {
  let y;
  try { y = JSON.parse(e.postData.contents) || {}; } catch (x) { y = {}; }
  return ContentService.createTextOutput(JSON.stringify(goi_(y.viec, y.the, y.d)))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Cổng duy nhất cho trình duyệt ---------- */

function goi_(viec, the, d) {
  try {
    d = d || {};
    if (viec === 'dangNhap') return { ok: true, data: dangNhap_(d) };
    const ctv = kiemThe_(the);
    const viecs = { danhSach: danhSach_, checkin: checkin_, checkout: checkout_, huy: huy_ };
    if (!Object.prototype.hasOwnProperty.call(viecs, viec)) throw loi_('Thao tác không hợp lệ.');
    return { ok: true, data: viecs[viec](d, ctv) };
  } catch (e) {
    if (e.ma) return { ok: false, ma: e.ma, loi: e.message };
    console.error(e.stack || e);
    return { ok: false, ma: 'MAYCHU', loi: 'Máy chủ gặp lỗi. Thử lại, nếu vẫn lỗi hãy báo BTC.' };
  }
}

function loi_(tin, ma) { const e = new Error(tin); e.ma = ma || 'DULIEU'; return e; }

/* ---------- Đăng nhập ---------- */

function dangNhap_(d) {
  const ten = chu_(d.ten, 40).replace(/\|/g, ' ');
  if (ten.length < 2) throw loi_('Nhập tên của bạn.');
  const cache = CacheService.getScriptCache();
  const sai = Number(cache.get('saiPin') || 0);
  if (sai >= 60) throw loi_('Có quá nhiều lần nhập sai PIN. Đợi 10 phút rồi thử lại.');
  const cd = caiDatSheet_(moDuLieu_());
  if (cd.pin.length < 6) throw loi_('BTC chưa đặt mã PIN (ít nhất 6 ký tự) trong tab Cài đặt.');
  if (String(d.pin || '').trim() !== cd.pin) {
    cache.put('saiPin', String(sai + 1), 600);
    Utilities.sleep(800);
    throw loi_('Mã PIN không đúng.');
  }
  const than = ten + '|' + (Date.now() + GIO_PHIEN * 3600e3) + '|' + dauPin_(cd.pin);
  return { the: than + '|' + ky_(than), ten: ten };
}

function ky_(s) {
  const khoa = PropertiesService.getScriptProperties().getProperty('KHOA');
  if (!khoa) throw loi_('BTC chưa chạy hàm caiDat.');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, khoa, Utilities.Charset.UTF_8));
}
function dauPin_(pin) { return ky_('pin:' + pin).slice(0, 12); }

/** Đổi PIN trong tab Cài đặt thì mọi thẻ cũ hết hiệu lực. */
function kiemThe_(the) {
  const m = String(the || '').split('|');
  const than = m.slice(0, 3).join('|');
  if (m.length !== 4 || ky_(than) !== m[3] || Number(m[1]) < Date.now() ||
      m[2] !== dauPin_(caiDatSheet_(moDuLieu_()).pin)) {
    throw loi_('Phiên đăng nhập đã hết. Đăng nhập lại để tiếp tục.', 'DANGNHAP');
  }
  return m[0];
}

/* ---------- Đọc dữ liệu ---------- */

let ssDuLieu_ = null, caiDatDaDoc_ = null;
function moDuLieu_() {
  if (ssDuLieu_) return ssDuLieu_;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw loi_('BTC chưa chạy hàm caiDat.');
  return (ssDuLieu_ = SpreadsheetApp.openById(id));
}

function caiDatSheet_(ss) {
  if (caiDatDaDoc_) return caiDatDaDoc_;
  const v = ss.getSheetByName('Cài đặt').getRange(1, 2, 3, 1).getDisplayValues();
  return (caiDatDaDoc_ = { pin: v[0][0].trim(), ten: v[1][0].trim(), form: v[2][0].trim() });
}

function boDau_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}
function chu_(s, dai) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, dai || 200); }

/** Tìm cột theo tiêu đề nên BTC thêm hoặc đổi chỗ cột trong form vẫn chạy. */
function docNguon_(boQuaCache) {
  const cache = CacheService.getScriptCache();
  if (!boQuaCache) {
    const n = Number(cache.get('ng_n') || 0);
    if (n) {
      const phan = [];
      for (let i = 0; i < n; i++) phan.push(cache.get('ng_' + i));
      if (phan.every(x => x !== null)) { try { return JSON.parse(phan.join('')); } catch (e) { /* đọc lại từ sheet */ } }
    }
  }
  const ss = SpreadsheetApp.openById(NGUON_ID);
  const s = ss.getSheets().filter(x => x.getSheetId() === NGUON_GID)[0] || ss.getSheets()[0];
  const v = s.getDataRange().getDisplayValues();
  const h = v[0].map(boDau_);
  const cot = {
    luc: 'dau thoi gian', em: 'email', ten: 'ho va ten', ns: 'ngay sinh', dv: 'don vi', sl: 'lan nao chua',
    nm: 'nhom mau', kg: 'thoi gian nao', gn: 'gan nhat', gt: 'gioi tinh', cn: 'can nang'
  };
  const vt = {};
  Object.keys(cot).forEach(k => { vt[k] = h.findIndex(x => x.indexOf(cot[k]) >= 0); });
  if (vt.ten < 0) throw loi_('Không tìm thấy cột HỌ VÀ TÊN trong sheet đăng ký của BTC.');
  const daCo = {};
  const ds = [];
  v.slice(1).forEach(r => {
    const o = {};
    Object.keys(vt).forEach(k => { o[k] = vt[k] < 0 ? '' : chu_(r[vt[k]]); });
    if (!o.ten) return;
    o.nm = o.nm.replace(/^nhóm máu\s*/i, '');
    let k = [o.luc, o.em.toLowerCase(), o.luc && o.em ? '' : boDau_(o.ten) + o.ns].join('|');
    while (daCo[k]) k += '+';
    daCo[k] = 1;
    o.k = k; delete o.luc;
    ds.push(o);
  });
  try {
    const j = JSON.stringify(ds), luu = {};
    let i = 0;
    for (; i * 30000 < j.length; i++) luu['ng_' + i] = j.slice(i * 30000, (i + 1) * 30000);
    luu.ng_n = String(i);
    cache.putAll(luu, 20);
  } catch (e) { /* cache chỉ để nhanh hơn */ }
  return ds;
}

function docPhieu_() {
  const s = moDuLieu_().getSheetByName('Hiến máu');
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, COT.length).getDisplayValues().map((r, i) => {
    const o = { dong: i + 2 };
    COT.forEach((c, j) => { o[c[0]] = r[j]; });
    return o;
  }).filter(o => o.so);
}

/** Số CCCD đầy đủ không gửi về điện thoại, chỉ gửi 4 số cuối. */
function choApp_(o) {
  const r = Object.assign({}, o);
  r.cc4 = String(o.cccd || '').slice(-4);
  delete r.cccd; delete r.dong; delete r.sua;
  return r;
}

function danhSach_(d) {
  const nguon = docNguon_(d.moi === true);
  const phieu = docPhieu_().filter(p => p.tt !== TT_HUY);
  const coPhieu = {};
  phieu.forEach(p => { coPhieu[p.k] = 1; });
  const cd = caiDatSheet_(moDuLieu_());
  return {
    ct: cd.ten, form: linkForm_(cd), luc: gio_(),
    ds: phieu.map(choApp_).concat(nguon.filter(n => !coPhieu[n.k]))
  };
}

function linkForm_(cd) {
  if (cd.form) return /^https:\/\//.test(cd.form) ? cd.form : '';
  const cache = CacheService.getScriptCache();
  let u = cache.get('form');
  if (u === null) {
    try { u = SpreadsheetApp.openById(NGUON_ID).getFormUrl() || ''; } catch (e) { u = ''; }
    cache.put('form', u, 3600);
  }
  return u;
}

/* ---------- Ghi dữ liệu ---------- */

function gio_() { return Utilities.formatDate(new Date(), MUI_GIO, 'dd/MM/yyyy HH:mm:ss'); }

/** Chặn nội dung bị Google Sheets hiểu thành công thức. */
function anToan_(x) { return typeof x === 'string' && /^[=+\-@']/.test(x) ? "'" + x : x; }

function ghiDong_(s, dong, o) {
  if (dong > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
  const r = s.getRange(dong, 1, 1, COT.length);
  r.setNumberFormats([COT.map(c => c[0] === 'so' || c[0] === 'ml' ? '0' : '@')]);
  r.setValues([COT.map(c => {
    const x = o[c[0]] == null ? '' : o[c[0]];
    return (c[0] === 'so' || c[0] === 'ml') && x !== '' ? Number(x) : anToan_(String(x));
  })]);
}

function nhatKy_(ctv, viec, so, chiTiet) {
  const s = moDuLieu_().getSheetByName('Nhật ký');
  s.appendRow([gio_(), anToan_(ctv), viec, so, anToan_(chiTiet || '')]);
}

function voiKhoa_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw loi_('Nhiều bàn đang lưu cùng lúc. Bấm lưu lại sau vài giây.');
  try { const r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}

function ngayHopLe_(s) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (!m) return false;
  const x = new Date(+m[3], +m[2] - 1, +m[1]);
  return x.getDate() === +m[1] && x.getMonth() === +m[2] - 1 && +m[3] > 1920 && x < new Date();
}

/** Cho cả người có trong form (d.k) và người CTV đăng ký giúp (không có d.k). */
function checkin_(d, ctv) {
  const o = {
    ten: chu_(d.ten, 80), ns: chu_(d.ns, 10), gt: chu_(d.gt, 5), dv: chu_(d.dv, 160), cn: chu_(d.cn, 12),
    cccd: chu_(d.cccd, 20).replace(/\s/g, '').toUpperCase()
  };
  if (!o.ten) throw loi_('Nhập họ và tên.');
  if (!ngayHopLe_(o.ns)) throw loi_('Ngày sinh phải đúng dạng ngày/tháng/năm, ví dụ 15/03/2005.');
  if (d.khac === true ? !/^[A-Z0-9]{6,20}$/.test(o.cccd) : !/^\d{12}$/.test(o.cccd)) {
    throw loi_(d.khac === true ? 'Số giấy tờ phải có 6 đến 20 chữ và số.' : 'Số CCCD phải đủ 12 chữ số.');
  }
  return voiKhoa_(() => {
    const tatCa = docPhieu_(), phieu = tatCa.filter(p => p.tt !== TT_HUY);
    const cu = phieu.filter(p => (d.k && p.k === d.k) || p.cccd === o.cccd)[0];
    if (cu) throw loi_(cu.ten + ' đã check-in lúc ' + cu.ciLuc.slice(11, 16) + ', số phiếu ' + cu.so + '.', 'TRUNG');
    const giong = phieu.filter(p => boDau_(p.ten) === boDau_(o.ten) && p.ns === o.ns)[0];
    if (giong && d.chacChan !== true) {
      throw loi_('Đã có ' + giong.ten + ' cùng ngày sinh, số phiếu ' + giong.so + '. Nếu đây là người khác, bấm cấp số lần nữa.', 'GIONG');
    }
    let goc = null;
    if (d.k) {
      const tim = x => x.k === d.k;
      goc = docNguon_(false).filter(tim)[0] || docNguon_(true).filter(tim)[0];
      if (!goc) throw loi_('Không còn thấy lượt đăng ký này trong sheet của BTC. Bấm làm mới danh sách.');
      o.nguon = 'Form BTC'; o.k = goc.k;
      ['em', 'sl', 'gn', 'nm', 'kg'].forEach(x => { o[x] = goc[x]; });
      o.sua = Object.keys(TEN_COT_SUA).filter(x => goc[x] !== o[x])
        .map(x => TEN_COT_SUA[x] + ': "' + goc[x] + '" → "' + o[x] + '"').join('; ');
    } else {
      o.nguon = 'CTV đăng ký giúp'; o.k = 'TAICHO|' + Utilities.getUuid();
      o.em = chu_(d.em, 100); o.sl = chu_(d.sl, 20); o.gn = chu_(d.gn, 80); o.nm = chu_(d.nm, 12);
    }
    const p = PropertiesService.getScriptProperties();
    o.so = Math.max(Number(p.getProperty('SO_CUOI') || 0), ...tatCa.map(x => Number(x.so) || 0)) + 1;
    o.tt = TT_VAO; o.ciLuc = gio_(); o.ciBoi = ctv;
    const s = moDuLieu_().getSheetByName('Hiến máu');
    ghiDong_(s, s.getLastRow() + 1, o);
    p.setProperty('SO_CUOI', String(o.so)); // số đã cấp không bao giờ dùng lại
    nhatKy_(ctv, 'Check-in', o.so, o.nguon + (o.sua ? '; ' + o.sua : ''));
    return choApp_(o);
  });
}

function timPhieu_(so) {
  const p = docPhieu_().filter(x => Number(x.so) === Number(so) && x.tt !== TT_HUY)[0];
  if (!p) throw loi_('Không tìm thấy số phiếu ' + chu_(so, 8) + '.');
  return p;
}

function checkout_(d, ctv) {
  const hien = d.kq === KQ_DA;
  if (!hien && d.kq !== KQ_KHONG) throw loi_('Chọn kết quả: đã hiến hoặc không hiến được.');
  const ml = Number(d.ml);
  if (hien && !(Number.isInteger(ml) && ml >= 50 && ml <= 600)) throw loi_('Lượng máu phải từ 50 đến 600 ml.');
  const nmx = chu_(d.nmx, 20);
  if (hien && !/^((O|A|B|AB)( Rh[+-])?|Chưa có kết quả)$/.test(nmx)) throw loi_('Chọn nhóm máu.');
  const ld = chu_(d.ld, 200);
  if (!hien && !ld) throw loi_('Chọn hoặc nhập lý do không hiến được.');
  return voiKhoa_(() => {
    const p = timPhieu_(d.so);
    const sua = p.tt === TT_RA;
    if (sua && d.sua !== true) throw loi_('Số ' + p.so + ' đã check-out lúc ' + p.coLuc.slice(11, 16) + ' bởi ' + p.coBoi + '.', 'TRUNG');
    Object.assign(p, {
      kq: d.kq, ml: hien ? ml : '', nmx: hien ? nmx : '', ld: hien ? '' : ld,
      qua: d.qua === true ? 'Có' : 'Không', giay: hien && d.giay === true ? 'Có' : 'Không',
      gc: chu_(d.gc, 300), tt: TT_RA, coLuc: sua ? p.coLuc : gio_(), coBoi: sua ? p.coBoi : ctv
    });
    ghiDong_(moDuLieu_().getSheetByName('Hiến máu'), p.dong, p);
    nhatKy_(ctv, sua ? 'Sửa check-out' : 'Check-out', p.so,
      [p.kq, p.ml && p.ml + ' ml', p.nmx, p.ld, 'Quà: ' + p.qua, 'Giấy: ' + p.giay, p.gc].filter(String).join('; '));
    return choApp_(p);
  });
}

/** Hủy check-in bấm nhầm. Dòng vẫn được giữ lại trong sheet, người đó trở về danh sách chưa đến. */
function huy_(d, ctv) {
  return voiKhoa_(() => {
    const p = timPhieu_(d.so);
    if (p.tt !== TT_VAO) throw loi_('Người này đã check-out nên không hủy được. Hãy sửa kết quả check-out.');
    p.tt = TT_HUY;
    ghiDong_(moDuLieu_().getSheetByName('Hiến máu'), p.dong, p);
    nhatKy_(ctv, 'Hủy check-in', p.so, p.ten);
    return { so: p.so };
  });
}
