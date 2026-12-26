/* Bản dùng thử: chạy đúng file may-chu/Code.gs trên một Google Sheets giả nằm trong bộ nhớ. */
window.MAY_THU = async (ma) => {
  ma ??= window.CODE_GS ?? await (await fetch('may-chu/Code.gs')).text();
  const sheet = (ten, v, id) => ({
    v, ten, getSheetId: () => id, getName: () => ten, setName(t) { delete tabs[this.ten]; this.ten = t; tabs[t] = this; return this; },
    getLastRow() { return this.v.length; }, getMaxRows: () => 1e6, setFrozenRows() {}, setColumnWidth() { return this; },
    getDataRange() { return this.getRange(1, 1, this.v.length, this.v[0].length); }, appendRow(r) { this.v.push(r.map(String)); },
    getRange(r, c, n, m) {
      const s = this.v, o = {
        getDisplayValues: () => Array.from({ length: n }, (_, i) => Array.from({ length: m }, (_, j) => String(s[r - 1 + i]?.[c - 1 + j] ?? ''))),
        setValues(x) { x.forEach((h, i) => { const d = (s[r - 1 + i] ??= []); h.forEach((y, j) => { d[c - 1 + j] = typeof y === 'string' && y[0] === "'" ? y.slice(1) : y; }); }); return o; }
      };
      for (const k of ['setFontWeight', 'setBackground', 'setNumberFormat', 'setNumberFormats']) o[k] = () => o;
      return o;
    }
  });
  const tabs = {};
  const bangTinh = { getSheets: () => [tabs.Sheet1 ?? Object.values(tabs)[0]], getSheetByName: t => tabs[t], insertSheet: t => (tabs[t] = sheet(t, [])), setSpreadsheetTimeZone() {}, getId: () => 'DULIEU', getUrl: () => '' };
  const nguon = sheet('form', [['Dấu thời gian', 'Địa chỉ email', 'HỌ VÀ TÊN', 'NGÀY SINH', 'ĐƠN VỊ CÔNG TÁC/HỌC TẬP', 'SỐ CCCD', ' BẠN ĐÃ HIẾN MÁU LẦN NÀO CHƯA?', 'NHÓM MÁU CỦA BẠN LÀ GÌ?', 'BẠN CÓ THỂ HIẾN MÁU TRONG THỜI GIAN NÀO?', 'LẦN GẦN NHẤT BẠN HIẾU MÁU LÀ KHI NÀO?', 'Giới tính', 'Cân nặng'],
    ...[['Trần Thử Nghiệm An', '12/03/2005', 'Trường Đại học Mẫu A', 'CHƯA', 'CHƯA BIẾT', 7, 'Chưa', 'Nam', '62kg'], ['Lê Thử Nghiệm Bình', '25/08/2003', 'Công ty Mẫu Xanh', '02 LẦN', 'NHÓM MÁU O', 7, '10/03/2026', 'Nam', '70'], ['Phạm Thử Nghiệm Chi', '04/11/2006', 'Trường Đại học Mẫu B', '01 LẦN', 'NHÓM MÁU B', 9, '24/11/2026', 'Nữ', '49kg'], ['Đỗ Thử Nghiệm Dung', '19/01/2004', 'Trường Cao đẳng Mẫu', 'CHƯA', 'CHƯA BIẾT', 9, '', 'Nữ', '41kg'], ['Vũ Thử Nghiệm Em', '30/06/1998', 'Đoàn phường Mẫu', 'TRÊN 05 LẦN', 'NHÓM MÁU AB', 7, 'Tháng 5/2026', 'Nam', '75kg'], ['Vũ Thử Nghiệm Em', '30/06/1998', 'Đoàn phường Mẫu', 'TRÊN 05 LẦN', 'NHÓM MÁU AB', 7, 'Tháng 5/2026', 'Nam', '75kg'], ['Hồ Thử Nghiệm Giang', '08/09/2026', 'Trường Đại học Mẫu A', 'CHƯA', 'NHÓM MÁU A', 9, 'Chưa', 'Nữ', '52kg'], ['Bùi Thử Nghiệm Hà', '14/02/2002', 'Câu lạc bộ Mẫu', '03 LẦN', 'NHÓM MÁU A', 9, '6/2026', 'Nữ', '55kg']]
      .map((r, i) => [`21/12/2026 9:4${i}:00`, `mau${i + 1}@example.com`, r[0], r[1], r[2], '', r[3], r[4], r[5] === 7 ? 'Từ 07g00 đến 09g00' : 'Từ 09g00 đến 11g00', r[6], r[7], r[8]])], 824798102);
  const kho = {}, nho = {};
  const moi = {
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => kho[k] ?? null, setProperty(k, v) { kho[k] = v; } }) },
    CacheService: { getScriptCache: () => ({ get: k => nho[k] ?? null, put(k, v) { nho[k] = v; }, putAll(o) { Object.assign(nho, o); } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    ContentService: {}, console: { log() {}, error: console.error.bind(console) },
    SpreadsheetApp: { create() { tabs.Sheet1 = sheet('Sheet1', []); return bangTinh; }, flush() {}, openById: id => id === 'DULIEU' ? bangTinh : { getSheets: () => [nguon], getFormUrl: () => 'https://example.com/form-dang-ky-mau' } },
    Utilities: {
      sleep() {}, getUuid: () => 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16)), Charset: {},
      computeHmacSha256Signature: (s, k) => { let h = 7; for (const c of s + k) h = (h * 31 + c.charCodeAt()) >>> 0; return h; }, base64EncodeWebSafe: h => 'k' + h.toString(36).padStart(12, '0'),
      formatDate: d => { const p = n => String(n).padStart(2, '0'); return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`; }
    }
  };
  /* mỗi lượt gọi chạy lại từ đầu, giống Apps Script */
  const may = () => new Function(...Object.keys(moi), ma + '\nreturn { goi_, caiDat };')(...Object.values(moi));
  may().caiDat(); tabs['Cài đặt'].v[0][1] = '123456';
  const chay = (viec, the, d) => JSON.parse(JSON.stringify(may().goi_(viec, the, d && JSON.parse(JSON.stringify(d)))));
  chay.tabs = tabs; chay.nguon = nguon;
  return chay;
};
