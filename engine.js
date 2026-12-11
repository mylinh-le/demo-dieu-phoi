/* ĐI HÀNG – BẢN DEMO
 * Chạy toàn bộ logic Apps Script (DiHang.gs) ngay trong trình duyệt:
 *  - SpreadsheetApp / LockService / Utilities giả lập trên bộ nhớ
 *  - dữ liệu đơn 100% giả lập, tạo theo ngày hôm nay
 *  - google.script.run giả lập → giao diện dùng y như bản thật
 */
var DEMO_KEY = 'dihang_demo_state_v1';
function demoTodayStr() { var d = new Date(); return d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate(); }

/* ---------------- Sheet giả lập ---------------- */
function MockSheet(name, data) { this.name = name; this.d = data || []; }
MockSheet.prototype = {
  getName: function () { return this.name; },
  setFrozenRows: function () {},
  setColumnWidth: function () {},
  deleteRow: function (r) { this.d.splice(r - 1, 1); },
  appendRow: function (a) { this.d.push(a.slice()); },
  getLastRow: function () { return this.d.length; },
  clear: function () { this.d = []; },
  getDataRange: function () {
    var s = this;
    return { getDisplayValues: function () {
      var w = 1; s.d.forEach(function (r) { if (r.length > w) w = r.length; });
      return s.d.map(function (r) { var o = []; for (var j = 0; j < w; j++) o.push(mockDisp(r[j])); return o; });
    } };
  },
  getRange: function (r, c, nr, nc) {
    var s = this; nr = nr || 1; nc = nc || 1;
    var f = {};
    ['setFontWeights', 'setFontColors', 'setBackgrounds', 'setFontSizes', 'setFontStyles', 'setWraps', 'setWrap', 'setVerticalAlignment', 'setFontWeight', 'setNumberFormat']
      .forEach(function (k) { f[k] = function () { return f; }; });
    f.getDisplayValue = function () { var R = s.d[r - 1] || []; return mockDisp(R[c - 1]); };
    f.getDisplayValues = function () {
      var o = [];
      for (var i = 0; i < nr; i++) { var R = s.d[r - 1 + i] || [], a = []; for (var j = 0; j < nc; j++) a.push(mockDisp(R[c - 1 + j])); o.push(a); }
      return o;
    };
    f.setValue = function (x) { while (s.d.length < r) s.d.push([]); s.d[r - 1][c - 1] = x; return f; };
    f.setValues = function (v) {
      v.forEach(function (row, i) {
        while (s.d.length < r + i) s.d.push([]);
        row.forEach(function (x, j) { s.d[r + i - 1][c + j - 1] = x; });
      });
      return f;
    };
    return f;
  }
};
function mockDisp(x) { return x == null ? '' : String(x).replace(/^'/, ''); }

var DEMO_SS = {
  sheets: [],
  getSheetByName: function (n) { for (var i = 0; i < this.sheets.length; i++) if (this.sheets[i].name === n) return this.sheets[i]; return null; },
  insertSheet: function (n) { var s = new MockSheet(n); this.sheets.push(s); return s; },
  deleteSheet: function (s) { this.sheets.splice(this.sheets.indexOf(s), 1); },
  getSheets: function () { return this.sheets.slice(); },
  toast: function () {},
  getUi: function () { return { createMenu: function () { var m = { addItem: function () { return m; }, addToUi: function () {} }; return m; } }; }
};
var SpreadsheetApp = { getActiveSpreadsheet: function () { return DEMO_SS; }, openById: function () { return DEMO_SS; }, getUi: function () { return DEMO_SS.getUi(); } };
var LockService = { getDocumentLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
var Utilities = { formatDate: function (d) { var z = function (n) { return (n < 10 ? '0' : '') + n; }; return z(d.getHours()) + ':' + z(d.getMinutes()) + ' ' + z(d.getDate()) + '/' + z(d.getMonth() + 1) + '/' + d.getFullYear(); } };
var HtmlService = {};
var ScriptApp = {};

/* ---------------- Dữ liệu giả lập ---------------- */
function demoRand(seed) { return function () { seed |= 0; seed = seed + 0x6D2B79F5 | 0; var t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

// [phường/xã, quận/huyện, tỉnh (cũ), trọng số, nhà xe] – địa danh hành chính công khai; nhà xe là tên hư cấu
var DEMO_LOC = [
  ['Phường Bến Nghé', 'Quận 1', 'Hồ Chí Minh', 6, 'Xanh Express'], ['Phường 14', 'Quận Gò Vấp', 'Hồ Chí Minh', 6, 'Xanh Express'],
  ['Phường 2', 'Quận Tân Bình', 'Hồ Chí Minh', 5, 'Phố Hoa Logistics'], ['Phường Tân Tạo', 'Quận Bình Tân', 'Hồ Chí Minh', 5, 'Phố Hoa Logistics'],
  ['Phường Thảo Điền', 'Thành phố Thủ Đức', 'Hồ Chí Minh', 5, 'Xanh Express'], ['Phường 6', 'Quận 4', 'Hồ Chí Minh', 3, 'Phố Hoa Logistics'],
  ['Xã Tân Xuân', 'Huyện Hóc Môn', 'Hồ Chí Minh', 3, 'Phố Hoa Logistics'], ['Phường Phú Cường', 'Thành phố Thủ Dầu Một', 'Bình Dương', 5, 'Đông Nam Xe'],
  ['Phường Dĩ An', 'Thành phố Dĩ An', 'Bình Dương', 4, 'Đông Nam Xe'], ['Phường Tân Phong', 'Thành phố Biên Hòa', 'Đồng Nai', 5, 'Đông Nam Xe'],
  ['Thị trấn Long Thành', 'Huyện Long Thành', 'Đồng Nai', 3, 'Đông Nam Xe'], ['Phường Rạch Dừa', 'Thành phố Vũng Tàu', 'Bà Rịa-Vũng Tàu', 4, 'Biển Đông Xe'],
  ['Phường 2', 'Thành phố Tây Ninh', 'Tây Ninh', 3, 'Đông Nam Xe'], ['Phường Tân Bình', 'Thành phố Đồng Xoài', 'Bình Phước', 2, 'Đông Nam Xe'],
  ['Phường Hưng Lợi', 'Quận Ninh Kiều', 'Cần Thơ', 4, 'Cửu Long Line'], ['Phường 2', 'Thành phố Tân An', 'Long An', 3, 'Cửu Long Line'],
  ['Phường 4', 'Thị xã Cai Lậy', 'Tiền Giang', 3, 'Cửu Long Line'], ['Thị trấn Ba Tri', 'Huyện Ba Tri', 'Bến Tre', 2, 'Cửu Long Line'],
  ['Phường Mỹ Quý', 'Thành phố Long Xuyên', 'An Giang', 3, 'Cửu Long Line'], ['Phường Vĩnh Lợi', 'Thành phố Rạch Giá', 'Kiên Giang', 3, 'Cửu Long Line'],
  ['Phường 6', 'Thành phố Cà Mau', 'Cà Mau', 2, 'Cửu Long Line'], ['Phường 1', 'Thị xã Ngã Năm', 'Sóc Trăng', 2, 'Cửu Long Line'],
  ['Phường An Thới', 'Thành phố Phú Quốc', 'Kiên Giang', 2, 'Đảo Ngọc Ship'], ['Phường Lộc Thọ', 'Thành phố Nha Trang', 'Khánh Hòa', 5, 'Biển Xanh Bus'],
  ['Phường Đô Vinh', 'Thành phố Phan Rang-Tháp Chàm', 'Ninh Thuận', 2, 'Biển Xanh Bus'], ['Phường Phú Thủy', 'Thành phố Phan Thiết', 'Bình Thuận', 3, 'Biển Xanh Bus'],
  ['Phường Bồng Sơn', 'Thị xã Hoài Nhơn', 'Bình Định', 3, 'Sông Hàn Line'], ['Xã An Phú', 'Thành phố Quảng Ngãi', 'Quảng Ngãi', 3, 'Sông Hàn Line'],
  ['Phường 1', 'Thành phố Đà Lạt', 'Lâm Đồng', 3, 'Lâm Viên nội tỉnh'], ['Phường 2', 'Thành phố Bảo Lộc', 'Lâm Đồng', 2, 'Lâm Viên nội tỉnh'],
  ['Thị trấn Phước An', 'Huyện Krông Pắk', 'Đắk Lắk', 3, 'Cao Nguyên Xe'], ['Thị trấn Chư Sê', 'Huyện Chư Sê', 'Gia Lai', 2, 'Cao Nguyên Xe'],
  ['Thị trấn Đăk Hà', 'Huyện Đắk Hà', 'Kon Tum', 2, 'Cao Nguyên Xe'], ['Phường Nghĩa Phú', 'Thành phố Gia Nghĩa', 'Đắk Nông', 1, 'Cao Nguyên Xe'],
  ['Phường Thạch Thang', 'Quận Hải Châu', 'Đà Nẵng', 3, 'Sông Hàn Line'], ['Phường Hòa Khánh Bắc', 'Quận Liên Chiểu', 'Đà Nẵng', 2, 'Sông Hàn Line'],
  ['Phường An Mỹ', 'Thành phố Tam Kỳ', 'Quảng Nam', 3, 'Sông Hàn Line'], ['Phường Vĩnh Điện', 'Thị xã Điện Bàn', 'Quảng Nam', 2, 'Sông Hàn Line'],
  ['Phường An Cựu', 'Thành phố Huế', 'Thừa Thiên Huế', 3, 'Sông Hàn Line'], ['Phường Nam Lý', 'Thành phố Đồng Hới', 'Quảng Bình', 2, 'Hồng Lam Xe'],
  ['Phường Bắc Hà', 'Thành phố Hà Tĩnh', 'Hà Tĩnh', 1, 'Hồng Lam Xe'], ['Phường Vinh Tân', 'Thành phố Vinh', 'Nghệ An', 3, 'Hồng Lam Xe'],
  ['Phường Điện Biên', 'Thành phố Thanh Hóa', 'Thanh Hoá', 2, 'Bắc Hà Cargo'], ['Phường Cửa Bắc', 'Thành phố Nam Định', 'Nam Định', 2, 'Bắc Hà Cargo'],
  ['Phường Dịch Vọng', 'Quận Cầu Giấy', 'Hà Nội', 3, 'Bắc Hà Cargo'], ['Phường Lạch Tray', 'Quận Ngô Quyền', 'Hải Phòng', 1, 'Bắc Hà Cargo']
];
var DEMO_STREET = ['Lê Lợi', 'Trần Hưng Đạo', 'Nguyễn Huệ', 'Hùng Vương', 'Quang Trung', 'Lý Thường Kiệt', 'Hai Bà Trưng', 'Nguyễn Trãi', 'Phan Chu Trinh', 'Lê Duẩn', 'Ngô Quyền', 'Võ Thị Sáu', 'Trần Phú', 'Điện Biên Phủ'];
var DEMO_PROD = [['Hoa mẫu 1', 'Cát tường đơn', 90, 60], ['Hoa mẫu 2', 'Ly kép trắng', 220, 25], ['Hoa mẫu 3', 'Cúc kim cương', 120, 30],
  ['Hoa mẫu 4', 'Cúc hoàng kim', 110, 30], ['Hoa mẫu 5', 'Ly đỏ', 250, 20], ['Hoa mẫu 6', 'Cúc mẫu đơn', 95, 40], ['Hoa mẫu 7', 'Elena', 85, 40]];
var DEMO_HO = ['Nguyễn', 'Trần', 'Lê', 'Phạm', 'Hoàng', 'Võ', 'Đặng', 'Bùi', 'Đỗ', 'Huỳnh', 'Phan', 'Ngô'];
var DEMO_TEN = ['Lan', 'Mai', 'Hoa', 'Thảo', 'Hương', 'Ngọc', 'Hạnh', 'Trang', 'Yến', 'Linh', 'Phương', 'Vy', 'Tâm', 'Nhung'];

function demoFmt(d) { var z = function (n) { return (n < 10 ? '0' : '') + n; }; return z(d.getDate()) + '/' + z(d.getMonth() + 1) + '/' + d.getFullYear(); }
function demoVnd(x) { return x ? String(x).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ' đ' : ''; }

function demoGenerate() {
  var R = demoRand(20261210), pick = function (a) { return a[Math.floor(R() * a.length)]; };
  var t = new Date(); t = new Date(t.getFullYear(), t.getMonth(), t.getDate());
  var add = function (d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); };
  // phân bố ngày nhận giống một đợt bán thật: dồn về sát ngày lễ
  var W = [1, 6, 9, 9, 22, 24, 10], N = 400, tot = 81, etas = [];
  W.forEach(function (w, i) { for (var k = 0; k < Math.round(N * w / tot); k++) etas.push(add(t, 5 + i)); });
  while (etas.length < N) etas.push(add(t, 9)); etas.length = N;
  for (var i = etas.length - 1; i > 0; i--) { var j = Math.floor(R() * (i + 1)), x = etas[i]; etas[i] = etas[j]; etas[j] = x; }
  var bag = []; DEMO_LOC.forEach(function (l, i) { for (var k = 0; k < l[3]; k++) bag.push(i); });
  var TWO = /Hà Nội|Hải Phòng|Nam Định|Nghệ An|Thanh Hoá|Hà Tĩnh|Quảng Bình|Huế|Phú Quốc|Đà Nẵng/;
  var rows = [['', '', '', 'KHÔNG TỰ Ý ĐIỀN TEXT', '', '', '', '', '', '', '', '', '', '', '', '', '', 'ĐIỀN TEXT THOẢI MÁI', '', ''],
    ['', 'ID', 'FFM ID', 'Người nhận', 'Ngày tạo đơn', 'Số điện thoại', 'Địa chỉ', 'Ngày nhận hàng dự kiến', 'Ghi chú nội bộ', 'Thông tin tên và số lượng các sản phẩm trong đơn',
      'Link hội thoại Pancake', 'Tổng số tiền', 'Phí VC thu của khách', 'Tổng tiền đơn hàng', 'Chuyển khoản', 'Trạng thái', 'Số tiền còn lại cần thanh toán', 'Cập nhật tình trạng đơn', 'Ghi chú thêm', 'Ngày đóng đơn']];
  var id = 500100;
  for (var n = 0; n < N; n++) {
    id += 1 + Math.floor(R() * 5);
    var L = DEMO_LOC[pick(bag)];
    var head = R() < 0.35 ? 'Shop hoa ' + pick(['An', 'Bình', 'Hồng', 'Mai', 'Ngọc', 'Phúc', 'Tâm', 'Xuân', 'Hạ']) + ' – ' + (1 + Math.floor(R() * 300)) + ' ' + pick(DEMO_STREET)
      : (R() < 0.5 ? (1 + Math.floor(R() * 399)) + ' ' + pick(DEMO_STREET) : 'Sạp hoa chợ ' + pick(['trung tâm', 'đầu mối', 'mới']));
    var addr = head + ', ' + L[0] + ', ' + L[1] + ', ' + L[2];
    var items = [], used = {}, total = 0, cnt = 1 + Math.floor(R() * 3);
    for (var k = 0; k < cnt; k++) {
      var P = pick(DEMO_PROD); if (used[P[0]]) continue; used[P[0]] = 1;
      var q = R() < 0.7 ? pick([P[3] / 2, P[3], P[3], P[3] * 2, P[3] * 1.5]) : pick([10, 15, 20, 25, 30]);
      q = Math.round(q); total += q * P[2] * 1000;
      items.push(P[0] + ': ' + P[1] + ' (' + P[2] + 'k/bó, thùng ' + P[3] + ' bó) x ' + q);
    }
    var eta = etas[n], lead = TWO.test(addr) ? 2 : 1, ship = add(eta, -lead), r = R();
    var pack = r < 0.6 ? demoFmt(ship) : (r < 0.63 ? demoFmt(add(ship, -1)) : '');
    var paid = pick([total, total, 0, Math.round(total / 2000) * 1000]), status = 'Đang đóng hàng', upd = '', note = '';
    if (n === 37 || n === 211 || n === 330) status = 'Đã hủy';
    if (n === 120 || n === 288) upd = 'ĐƠN BỊ TRÙNG';
    if (total - paid && R() < 0.25) note = 'CHƯA CK';
    var etaTxt = (n === 58 || n === 199 || n === 351) ? '' : '00:00 ' + demoFmt(eta);
    var car = n === 77 ? '' : L[4];
    var ph = '0009 ' + String(100 + Math.floor(R() * 900)) + ' ' + String(100 + Math.floor(R() * 900));
    rows.push(['', String(id), '', pick(DEMO_HO) + ' ' + pick(DEMO_TEN), demoFmt(add(t, -3)), "'" + ph, addr, etaTxt, car, items.join(';\n'), '',
      demoVnd(total), '0 đ', demoVnd(total), demoVnd(paid), status, demoVnd(total - paid), upd, note, pack]);
  }
  DEMO_SS.sheets = [];
  DEMO_SS.insertSheet('CAU_HINH').d = [['link_file_don', ''], ['ten_tab_don', 'DON_HANG'], ['ghi_chu', 'Bản demo'],
    ['nguoi_gui (in trên tem thùng)', 'Vườn Hoa Demo'], ['sdt_nguoi_gui', '0009 000 000'], ['ghi_chu_tem', 'HÀNG TƯƠI – NHẸ TAY – KHÔNG XẾP ĐÈ']];
  DEMO_SS.insertSheet('DON_HANG').d = rows;
  DEMO_SS.insertSheet('SP_CHUAN_BI').d = [['san_pham', 'mo_ta', 'so_ngay_chuan_bi_truoc_ngay_di', 'ghi_chu']]
    .concat(DEMO_PROD.map(function (p) { return [p[0], p[1], 1, '']; }));
  DEMO_SS.insertSheet('TAI_KHOAN').d = [['ten_dang_nhap', 'ma_pin', 'ho_ten', 'vai_tro', 'dang_dung'],
    ['dieuphoi', "'1234", 'Chị Điều Phối (demo)', 'dieu_phoi', 'x'], ['kho', "'1111", 'Anh Kho (demo)', 'kho', 'x'], ['sale', "'2222", 'Bạn Sale (demo)', 'sale', 'x']];
  demoState.gen = demoTodayStr();
}

/* ---------------- Lưu / khôi phục trên máy người xem ---------------- */
var demoState = { gen: '' };
function demoSave() {
  try { localStorage.setItem(DEMO_KEY, JSON.stringify({ gen: demoState.gen, sheets: DEMO_SS.sheets.map(function (s) { return [s.name, s.d]; }) })); } catch (e) {}
}
function demoLoad() {
  try {
    var j = JSON.parse(localStorage.getItem(DEMO_KEY) || 'null');
    if (j && j.gen === demoTodayStr()) { DEMO_SS.sheets = j.sheets.map(function (x) { return new MockSheet(x[0], x[1]); }); demoState.gen = j.gen; return true; }
  } catch (e) {}
  return false;
}
function demoReset() { try { localStorage.removeItem(DEMO_KEY); localStorage.removeItem('dh_cred'); } catch (e) {} demoGenerate(); demoSeedActivity(); demoSave(); }
/**
 * ĐI HÀNG – xuất file hàng cần đi mỗi ngày + tổng hợp sản phẩm cho kho chuẩn bị/cắt hàng.
 *
 * Quy trình:
 *   1. Sale chốt đơn (Pancake) → đơn đổ về tab đơn (cấu trúc giống file CHỐT SEN ĐÁ).
 *   2. Trước ngày đi đơn đầu tiên 3 ngày: chốt xong "Ngày nhận hàng dự kiến" cho toàn bộ đơn.
 *   3. Menu  Đi hàng → Xuất file đi hàng.
 *      Ngày đi = Ngày nhận dự kiến − số ngày theo tỉnh (tab QUY_TAC_DI_HANG):
 *        2 ngày: đảo, Nghệ An trở ra Bắc, Hà Tĩnh → Đà Nẵng
 *        1 ngày: Quảng Nam trở vào Cà Mau, Tây Nguyên, Lâm Đồng
 *   4. Kết quả: tab TONG_HOP + mỗi ngày đi 1 tab "DI dd/MM" (nhóm theo nhà xe, in/tải được).
 *
 * Nguồn đơn: tab CAU_HINH. Để trống link → đọc tab DON_HANG trong chính file này.
 * File chỉ ĐỌC nguồn đơn, không sửa gì bên đó.
 */

var DH = {
  CFG: 'CAU_HINH', ORDERS: 'DON_HANG', RULES: 'QUY_TAC_DI_HANG', PREP: 'SP_CHUAN_BI',
  OUT: 'TONG_HOP', DAY_PREFIX: 'DI ',
  SKIP_STATUS: /hủy|huỷ|hoàn|đã giao|giao thành công/i,
  SKIP_NOTE: /trùng|hủy đơn|huỷ đơn/i,
  DEFAULT_PREP: 1,
  TZ: 'Asia/Ho_Chi_Minh'
};
var DH_DOW = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Đi hàng')
    .addItem('Mở giao diện', 'moGiaoDien')
    .addItem('Xuất file đi hàng', 'xuatFileDiHang')
    .addItem('Xoá các tab "DI dd/MM" cũ', 'xoaTabDiCu')
    .addToUi();
}

/* =============================== CHẠY CHÍNH =============================== */
function dhCompute_(ss) {
  var src = dhSource_(ss);
  var rules = dhRules_(ss);
  var raw = dhReadOrders_(src);
  var adj = dhAdjMap_(ss);
  var orders = [], skipped = [], issues = [], late = [];
  raw.forEach(function (o) {
    if (o.skip) { skipped.push(o); return; }
    var a = adj[String(o.id)] || {};
    // 1) Sửa dữ liệu gốc (từ tab Cần kiểm tra): ngày nhận, số ngày đi trước → ảnh hưởng cả lịch cắt
    if (a.eta) { o.eta = a.eta; o.etaFixed = true; }
    var r = dhRegion_(o.addr, rules);
    o.days = r.days; o.region = r.label;
    if (a.lead) { o.days = a.lead; o.region = (r.label === '?' ? '' : r.label + ' · ') + 'sửa tay ' + a.lead + ' ngày'; }
    else if (r.warn && !a.ignore) issues.push([o.id, o.name, r.warn, o.addr, 'region', r.days]);
    if (!o.eta) { issues.push([o.id, o.name, 'Thiếu ngày nhận hàng dự kiến – chưa xếp ngày đi', o.addr, 'eta', '']); o.ship = null; }
    else o.ship = dhAdd_(o.eta, -o.days);
    if (o.ship && o.pack && o.pack.getTime() !== o.ship.getTime() && !a.ignore && !a.lead)
      issues.push([o.id, o.name, 'Ngày đóng đơn ' + dhFmt_(o.pack) + ' khác ngày đi tự tính ' + dhFmt_(o.ship) + ' (' + o.region + ')', o.addr, 'pack',
        dhFmt_(o.pack) + '|' + Math.round((o.eta - o.pack) / 864e5)]);
    if (!o.items.length) issues.push([o.id, o.name, 'Không đọc được sản phẩm', o.prodTxt, 'prod', '']);
    // 2) Điều phối đổi xe / dời ngày đi (trễ xe) → không đổi lịch cắt
    o.shipOrig = o.ship; o.carrierOrig = o.carrier; o.etaOrig = o.eta;
    o.reason = a.reason; o.adjAt = a.at;
    if (a.carrier && dhNorm_(a.carrier) !== dhNorm_(o.carrier)) { o.carrier = a.carrier; o.carChanged = !!o.carrierOrig; }
    if (a.ship && o.ship && a.ship.getTime() !== o.ship.getTime()) {
      var delta = Math.round((a.ship - o.ship) / 864e5);
      o.ship = a.ship; o.moved = delta;
      o.eta = dhAdd_(o.eta, delta);
      if (delta > 0) late.push(o);
    }
    if (!o.carrier) issues.push([o.id, o.name, 'Chưa có nhà xe (cột Ghi chú nội bộ)', o.addr, 'car', '']);
    orders.push(o);
  });
  var prep = dhPrepDays_(ss, orders);
  var prods = dhProducts_(orders);
  return { src: src, orders: orders, skipped: skipped, issues: issues, prep: prep, prods: prods, late: late };
}

function xuatFileDiHang() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var c = dhCompute_(ss);
  dhWriteSummary_(ss, c.src, c.orders, c.prods, c.prep, c.issues, c.skipped);
  var n = dhWriteDayTabs_(ss, c.orders, c.prods);
  var msg = 'Đã xuất ' + n + ' ngày đi, ' + c.orders.filter(function (o) { return o.ship; }).length + ' đơn. Cần kiểm tra: ' + c.issues.length + '.';
  try { ss.toast(msg, 'Đi hàng', 10); } catch (e) {}
  return msg;
}

/* =============================== GIAO DIỆN =============================== */
/** Web app (Triển khai → Ứng dụng web) */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('GiaoDien').setTitle('Đi hàng')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
/** Mở giao diện ngay trong Sheet (không cần triển khai) */
function moGiaoDien() {
  var html = HtmlService.createHtmlOutputFromFile('GiaoDien').setWidth(1200).setHeight(800);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Đi hàng');
}

/** Dữ liệu cho giao diện (chỉ đọc nguồn đơn, không ghi gì) */
function getDiHangData(cred) {
  var me = dhAuth_(cred, 'xem');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var c = dhCompute_(ss);
  var packed = dhPackedMap_(ss);
  var byDay = {};
  c.orders.forEach(function (o) {
    if (!o.ship) return;
    var k = o.ship.getTime();
    (byDay[k] = byDay[k] || []).push({
      id: o.id, name: o.name, phone: o.phone, addr: o.addr, eta: dhFmt_(o.eta), carrier: o.carrier || '(chưa có nhà xe)',
      items: o.items.map(function (it) { return [it.key, it.qty]; }), boxes: dhRound_(dhBoxes_(o)),
      cod: dhMoney_(o.remain), notes: o.notes, region: o.region, lead: o.days, packed: packed[o.id] || '',
      carrierOrig: o.carrierOrig || '', carChanged: !!o.carChanged, moved: o.moved || 0,
      shipOrig: dhFmt_(o.shipOrig), etaOrig: dhFmt_(o.etaOrig), cutT: o.shipOrig ? o.shipOrig.getTime() : 0,
      reason: o.reason || '', adjAt: o.adjAt || ''
    });
  });
  var days = Object.keys(byDay).sort().map(function (k) {
    var d = new Date(Number(k));
    return { date: dhFmt_(d), dow: DH_DOW[d.getDay()], t: Number(k), orders: byDay[k] };
  });
  var first = days.length ? new Date(days[0].t) : null;
  return {
    me: { name: me.name, role: me.role },
    updated: dhFmt_(new Date()) + ' ' + ('0' + new Date().getHours()).slice(-2) + ':' + ('0' + new Date().getMinutes()).slice(-2),
    source: (c.src.url ? 'File ngoài · ' : 'File này · ') + c.src.tab,
    sender: c.src.sender, senderPhone: c.src.senderPhone, labelNote: c.src.labelNote,
    today: dhToday_().getTime(),
    firstShip: first ? dhFmt_(first) : '', deadline: first ? dhFmt_(dhAdd_(first, -3)) : '',
    products: c.prods.map(function (p) { return { key: p.key, name: p.name, unit: p.unit || '', per: p.per, prep: c.prep[p.key.toUpperCase()] || 0 }; }),
    days: days,
    issues: c.issues,
    late: c.late.map(function (o) { return [o.id, o.name, o.phone, o.carrier, dhFmt_(o.etaOrig), dhFmt_(o.eta), o.reason || '']; }),
    carriers: Object.keys(c.orders.reduce(function (m, o) { if (o.carrierOrig) m[o.carrierOrig] = 1; if (o.carrier) m[o.carrier] = 1; return m; }, {}))
      .sort(function (a, b) { return a.localeCompare(b, 'vi'); }),
    skipped: c.skipped.map(function (o) { return [o.id, o.name, o.skip, o.addr]; })
  };
}

/* =============================== TÀI KHOẢN & NHẬT KÝ =============================== */
var DH_USERS = 'TAI_KHOAN', DH_LOG = 'NHAT_KY';
// vai trò: dieu_phoi = xem + đánh dấu đóng + đổi xe/dời đơn/sửa lỗi; kho = xem + đánh dấu đóng; sale = chỉ xem
var DH_ROLE = { dieu_phoi: 3, kho: 2, sale: 1, xem: 1 };
function dhUsers_(ss) {
  var sh = ss.getSheetByName(DH_USERS);
  if (!sh) {
    sh = ss.insertSheet(DH_USERS);
    sh.getRange(1, 1, 4, 5).setValues([
      ['ten_dang_nhap', 'ma_pin', 'ho_ten', 'vai_tro (dieu_phoi / kho / sale)', 'dang_dung (x)'],
      ['admin', '1234', 'Quản trị', 'dieu_phoi', 'x'],
      ['kho1', '1111', 'Kho 1', 'kho', 'x'],
      ['sale1', '2222', 'Sale 1', 'sale', 'x']]);
    sh.setFrozenRows(1);
  }
  var m = {};
  sh.getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    var u = dhNorm_(r[0]).replace(/\s/g, '');
    if (u && String(r[4] || '').trim()) m[u] = { u: u, pin: String(r[1]).trim(), name: r[2] || r[0], role: dhNorm_(r[3]).replace(/\s/g, '_') || 'sale' };
  });
  return m;
}
/** Kiểm tra tài khoản; need = 'xem' | 'kho' | 'dieu_phoi' */
function dhAuth_(cred, need) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var u = dhUsers_(ss)[dhNorm_(cred && cred.u).replace(/\s/g, '')];
  if (!u || u.pin !== String(cred.p || '').trim()) throw new Error('Sai tên đăng nhập hoặc mã PIN (hoặc tài khoản đã bị khoá).');
  if ((DH_ROLE[u.role] || 1) < (DH_ROLE[need] || 1)) throw new Error('Tài khoản "' + u.name + '" không có quyền thao tác này.');
  return u;
}
function login(cred) { var u = dhAuth_(cred, 'xem'); dhLog_(u, 'Đăng nhập', '', ''); return { name: u.name, role: u.role, u: u.u }; }
function dhNow_() { var d = new Date(); return dhFmt_(d) + ' ' + ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2); }
function dhLog_(u, action, ids, detail) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(DH_LOG);
    if (!sh) { sh = ss.insertSheet(DH_LOG); sh.getRange(1, 1, 1, 5).setValues([['thoi_gian', 'nguoi', 'thao_tac', 'ma_don', 'chi_tiet']]); sh.setFrozenRows(1); }
    var list = [].concat(ids || ''), rows = list.map(function (id) { return [dhNow_(), u.name + ' (' + u.u + ')', action, id ? "'" + id : '', detail || '']; });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  } catch (e) {}
}
/** 300 dòng nhật ký mới nhất (chỉ điều phối) */
function getLog(cred) {
  dhAuth_(cred, 'dieu_phoi');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DH_LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  var n = Math.min(300, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 5).getDisplayValues().reverse();
}

/** Kho tick "Đã đóng" – lưu ở tab DA_DONG (ID | thời gian) */
function setPacked(id, on, cred) {
  var user = dhAuth_(cred, 'kho');
  var ss = SpreadsheetApp.getActiveSpreadsheet(), lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    var sh = ss.getSheetByName('DA_DONG') || ss.insertSheet('DA_DONG');
    if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, 3).setValues([['ID', 'da_dong_luc', 'nguoi_dong']]);
    var v = sh.getDataRange().getDisplayValues(), row = -1;
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) { row = i + 1; break; }
    var stamp = dhFmt_(new Date()) + ' ' + ('0' + new Date().getHours()).slice(-2) + ':' + ('0' + new Date().getMinutes()).slice(-2);
    if (on) { if (row < 0) sh.appendRow(["'" + id, stamp, user.name]); else sh.getRange(row, 2, 1, 2).setValues([[stamp, user.name]]); }
    else if (row > 0) sh.deleteRow(row);
    dhLog_(user, on ? 'Đánh dấu đã đóng' : 'Bỏ đánh dấu đã đóng', id, '');
    return on ? stamp + ' · ' + user.name : '';
  } finally { lock.releaseLock(); }
}
function dhPackedMap_(ss) {
  var sh = ss.getSheetByName('DA_DONG'), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getDataRange().getDisplayValues().slice(1).forEach(function (r) { if (r[0]) m[String(r[0])] = r[1] + (r[2] ? ' · ' + r[2] : ''); });
  return m;
}

/* =============================== ĐIỀU CHỈNH (đổi xe / dời ngày) =============================== */
var DH_ADJ = 'DIEU_CHINH';
function dhAdjSheet_(ss) {
  var sh = ss.getSheetByName(DH_ADJ);
  if (!sh) {
    sh = ss.insertSheet(DH_ADJ);
    sh.setFrozenRows(1);
  }
  if (sh.getRange(1, 8).getDisplayValue() !== 'bo_qua_canh_bao')
    sh.getRange(1, 1, 1, 8).setValues([['ID', 'nha_xe_moi', 'ngay_di_moi (dd/MM/yyyy)', 'ly_do', 'cap_nhat_luc', 'ngay_nhan_moi (dd/MM/yyyy)', 'so_ngay_di_truoc', 'bo_qua_canh_bao']]);
  return sh;
}
function dhAdjMap_(ss) {
  var sh = ss.getSheetByName(DH_ADJ), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    if (r[0]) m[String(r[0]).trim()] = { carrier: String(r[1] || '').trim(), ship: dhDate_(r[2]), reason: r[3], at: r[4],
      eta: dhDate_(r[5]), lead: Number(r[6]) || 0, ignore: !!String(r[7] || '').trim() };
  });
  return m;
}
/** Ghi điều chỉnh cho nhiều đơn. ch = {carrier?, ship? (dd/MM/yyyy), reason?}; trường bỏ trống = giữ nguyên điều chỉnh cũ */
function setAdjust(ids, ch, cred) {
  var user = dhAuth_(cred, 'dieu_phoi');
  var ss = SpreadsheetApp.getActiveSpreadsheet(), lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    var sh = dhAdjSheet_(ss), v = sh.getDataRange().getDisplayValues(), pos = {};
    for (var i = 1; i < v.length; i++) if (v[i][0]) pos[String(v[i][0]).trim()] = i + 1;
    var now = dhNow_() + ' · ' + user.name;
    var add = [];
    ids.forEach(function (id) {
      id = String(id);
      var r = pos[id], old = r ? v[r - 1].concat(['', '', '', '', '', '', '', '']) : ['', '', '', '', '', '', '', ''];
      var dt = function (x) { return x ? "'" + x : ''; };
      var row = ["'" + id, ch.carrier != null ? ch.carrier : old[1], ch.ship != null ? dt(ch.ship) : dt(old[2]), ch.reason != null ? ch.reason : old[3], now,
                 ch.eta != null ? dt(ch.eta) : dt(old[5]), ch.lead != null ? ch.lead : old[6], ch.ignore != null ? ch.ignore : old[7]];
      if (r) sh.getRange(r, 1, 1, 8).setValues([row]); else add.push(row);
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 8).setValues(add);
    var d = [];
    if (ch.carrier) d.push('nhà xe → ' + ch.carrier); if (ch.ship) d.push('ngày đi → ' + ch.ship); if (ch.eta) d.push('ngày nhận → ' + ch.eta);
    if (ch.lead) d.push('đi trước ' + ch.lead + ' ngày'); if (ch.ignore) d.push('bỏ qua cảnh báo'); if (ch.reason) d.push('lý do: ' + ch.reason);
    dhLog_(user, 'Điều chỉnh đơn', ids, d.join('; '));
    return ids.length;
  } finally { lock.releaseLock(); }
}
/** Bỏ điều chỉnh → đơn quay về nhà xe và ngày đi gốc */
function clearAdjust(id, cred) {
  var user = dhAuth_(cred, 'dieu_phoi');
  var ss = SpreadsheetApp.getActiveSpreadsheet(), lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(DH_ADJ); if (!sh) return 0;
    var v = sh.getDataRange().getDisplayValues();
    for (var i = v.length - 1; i >= 1; i--) if (String(v[i][0]).trim() === String(id)) sh.deleteRow(i + 1);
    dhLog_(user, 'Bỏ điều chỉnh (về như gốc)', id, '');
    return 1;
  } finally { lock.releaseLock(); }
}

function xoaTabDiCu() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheets().forEach(function (sh) { if (sh.getName().indexOf(DH.DAY_PREFIX) === 0) ss.deleteSheet(sh); });
}

/* =============================== ĐỌC NGUỒN =============================== */
function dhSource_(ss) {
  var sh = ss.getSheetByName(DH.CFG);
  if (!sh) {
    sh = ss.insertSheet(DH.CFG);
    sh.getRange(1, 1, 3, 2).setValues([
      ['link_file_don (để trống = dùng tab DON_HANG của file này)', ''],
      ['ten_tab_don', DH.ORDERS],
      ['ghi_chu', 'Khi dùng thật: dán link file CHỐT (VD SEN ĐÁ SỈ) vào B1 và tên tab đợt bán vào B2.']]);
  }
  if (!sh.getRange(4, 1).getDisplayValue()) sh.getRange(4, 1, 3, 2).setValues([
    ['nguoi_gui (in trên tem thùng)', 'Nhà vườn Demo'], ['sdt_nguoi_gui', ''], ['ghi_chu_tem', 'HÀNG TƯƠI – NHẸ TAY – KHÔNG XẾP ĐÈ']]);
  var v = sh.getRange(1, 2, 6, 1).getDisplayValues();
  return { url: String(v[0][0] || '').trim(), tab: String(v[1][0] || DH.ORDERS).trim(),
           sender: String(v[3][0] || '').trim(), senderPhone: String(v[4][0] || '').trim(), labelNote: String(v[5][0] || '').trim() };
}

function dhReadOrders_(src) {
  var file = SpreadsheetApp.getActiveSpreadsheet();
  if (src.url) { var m = src.url.match(/\/d\/([a-zA-Z0-9_-]+)/); file = SpreadsheetApp.openById(m ? m[1] : src.url); }
  var sh = file.getSheetByName(src.tab);
  if (!sh) throw new Error('Không thấy tab đơn "' + src.tab + '"');
  var v = sh.getDataRange().getDisplayValues();
  var hr = -1;
  for (var r = 0; r < Math.min(10, v.length); r++) if (v[r].join('|').indexOf('Thông tin tên và số lượng') >= 0) { hr = r; break; }
  if (hr < 0) throw new Error('Không thấy dòng tiêu đề (cột "Thông tin tên và số lượng các sản phẩm trong đơn")');
  var H = v[hr].map(dhNorm_);
  function col(k) { for (var c = 0; c < H.length; c++) if (H[c].indexOf(k) === 0) return c; return -1; }
  var C = { id: col('id'), name: col('nguoi nhan'), phone: col('so dien thoai'), addr: col('dia chi'), eta: col('ngay nhan hang du kien'),
            carrier: col('ghi chu noi bo'), prod: col('thong tin ten va so luong'), status: col('trang thai'),
            remain: col('so tien con lai'), upd: col('cap nhat tinh trang'), note: col('ghi chu them'), pack: col('ngay dong don') };
  function g(row, k) { return C[k] >= 0 ? String(row[C[k]] || '').trim() : ''; }
  var out = [];
  for (var i = hr + 1; i < v.length; i++) {
    var row = v[i], id = g(row, 'id'), prodTxt = g(row, 'prod');
    if (!id || !prodTxt) continue;
    var status = g(row, 'status'), notes = (g(row, 'upd') + ' ' + g(row, 'note')).trim();
    out.push({
      id: id, name: g(row, 'name'), phone: g(row, 'phone'), addr: g(row, 'addr'), eta: dhDate_(g(row, 'eta')),
      carrier: g(row, 'carrier'), prodTxt: prodTxt, items: dhParseItems_(prodTxt), status: status,
      remain: g(row, 'remain'), notes: notes, pack: dhDate_(g(row, 'pack')),
      skip: DH.SKIP_STATUS.test(status) ? status : (DH.SKIP_NOTE.test(notes) ? notes : '')
    });
  }
  return out;
}

/** "Hoa mẫu 2: Ly kép trắng (220k/bó, thùng 25 bó) x 50;\n..." → [{key,name,per,unit,qty}] */
function dhParseItems_(txt) {
  var map = {}, order = [];
  String(txt).split(/;|\n/).map(function (s) { return s.trim(); }).filter(String).forEach(function (line) {
    var mq = line.match(/x\s*(\d+(?:[.,]\d+)?)\s*$/i);
    if (!mq) return;
    var qty = Number(mq[1].replace(',', '.')), body = line.slice(0, mq.index).trim();
    var key = body, name = '', ci = body.indexOf(':');
    if (ci > 0) { key = body.slice(0, ci).trim(); name = body.slice(ci + 1).replace(/\(.*\)/, '').trim(); }
    var mp = body.match(/thùng\s*(\d+)\s*([^\s,)]+)?/i);
    var k = key.toUpperCase();
    if (!map[k]) { map[k] = { key: key, name: name, per: mp ? Number(mp[1]) : 0, unit: mp && mp[2] ? mp[2] : '', qty: 0 }; order.push(k); }
    map[k].qty += qty;
  });
  return order.map(function (k) { return map[k]; });
}

/* =============================== QUY TẮC TỈNH =============================== */
var DH_DEFAULT_RULES = [
  // [phạm vi, từ khoá, số ngày, khu vực]
  ['dia_chi', 'phu quoc|con dao|ly son|phu quy|cat ba|co to|van don|bach long vi|con co|hon son|nam du|ba lua|hon tre|binh ba', 2, 'Đảo'],
  ['dia_chi', 'quang nam|tam ky|hoi an|dien ban|que son|nui thanh|thang binh|duy xuyen|dai loc|phu ninh|tien phuoc|hiep duc|nong son|nam giang|dong giang|tay giang|bac tra my|nam tra my|phuoc son|nui thanh', 1, 'Quảng Nam (cũ)'],
  ['tinh', 'ha noi|hai phong|quang ninh|bac giang|bac ninh|bac kan|cao bang|dien bien|ha giang|ha nam|hai duong|hung yen|hoa binh|lai chau|lang son|lao cai|nam dinh|ninh binh|phu tho|son la|thai binh|thai nguyen|thanh hoa|tuyen quang|vinh phuc|yen bai|nghe an', 2, 'Nghệ An trở ra Bắc'],
  ['tinh', 'ha tinh|quang binh|quang tri|thua thien hue|hue|da nang', 2, 'Hà Tĩnh → Đà Nẵng'],
  ['tinh', 'quang ngai|binh dinh|phu yen|khanh hoa|ninh thuan|binh thuan|kon tum|gia lai|dak lak|dak nong|lam dong|binh phuoc|tay ninh|binh duong|dong nai|ba ria vung tau|ho chi minh|long an|tien giang|ben tre|tra vinh|vinh long|dong thap|an giang|kien giang|can tho|hau giang|soc trang|bac lieu|ca mau', 1, 'Quảng Nam trở vào'],
  ['ghi_chu', 'Phạm vi: dia_chi = tìm trong cả địa chỉ (xét trước); tinh = so với tỉnh ở cuối địa chỉ. Từ khoá viết không dấu, cách nhau bằng |. Sửa số ngày ở cột C.', '', '']
];

function dhRules_(ss) {
  var sh = ss.getSheetByName(DH.RULES);
  if (!sh) {
    sh = ss.insertSheet(DH.RULES);
    sh.getRange(1, 1, 1, 4).setValues([['pham_vi', 'tu_khoa (không dấu, cách bằng |)', 'so_ngay_di_truoc_ngay_nhan', 'khu_vuc']]);
    sh.getRange(2, 1, DH_DEFAULT_RULES.length, 4).setValues(DH_DEFAULT_RULES);
  }
  var v = sh.getDataRange().getDisplayValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    var scope = dhNorm_(v[i][0]).replace(/_/g, ' ');
    if (scope !== 'dia chi' && scope !== 'tinh') continue;
    out.push({ scope: scope, words: String(v[i][1]).split('|').map(dhNorm_).filter(String), days: Number(String(v[i][2]).replace(',', '.')) || 0, label: v[i][3] });
  }
  return out;
}

function dhRegion_(addr, rules) {
  var a = ' ' + dhNorm_(addr).replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ') + ' ';
  for (var i = 0; i < rules.length; i++) {
    var r = rules[i]; if (r.scope !== 'dia chi') continue;
    for (var j = 0; j < r.words.length; j++) if (a.indexOf(' ' + r.words[j] + ' ') >= 0) return { days: r.days, label: r.label };
  }
  var segs = String(addr).split(',').map(dhProv_).filter(String).reverse().slice(0, 2);
  for (var s = 0; s < segs.length; s++) {
    for (var k = 0; k < rules.length; k++) {
      if (rules[k].scope !== 'tinh') continue;
      if (rules[k].words.indexOf(segs[s]) >= 0) {
        var res = { days: rules[k].days, label: rules[k].label };
        if (segs[s] === 'da nang' && !/hai chau|thanh khe|son tra|ngu hanh son|lien chieu|cam le|hoa vang|hoa khanh|hoa minh|an hai|my an|khue trung|hoa cuong|hoa xuan|hoa phong|hoa tien|hoa son|hoa ninh|hoa lien|hoa bac/.test(a)) res.warn = 'Địa chỉ Đà Nẵng (mới) – nếu thuộc Quảng Nam cũ thì chỉ cần đi trước 1 ngày, đang tính 2 ngày';
        return res;
      }
    }
  }
  return { days: 1, label: '?', warn: 'Không nhận ra tỉnh – tạm tính đi trước 1 ngày' };
}

function dhProv_(s) {
  return dhNorm_(s).replace(/[-–]/g, ' ').replace(/^(tinh|thanh pho|tp\.?|t\.)\s+/, '').replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, ' ').trim()
    .replace(/^ba ria vung tau$|^ba ria  vung tau$/, 'ba ria vung tau').replace(/^tp ho chi minh$|^hcm$|^sai gon$/, 'ho chi minh')
    .replace(/^dac lac$|^daklak$|^dak lac$/, 'dak lak').replace(/^khanh hoa$/, 'khanh hoa');
}

/* =============================== SẢN PHẨM =============================== */
function dhPrepDays_(ss, orders) {
  var sh = ss.getSheetByName(DH.PREP);
  if (!sh) {
    sh = ss.insertSheet(DH.PREP);
    sh.getRange(1, 1, 1, 4).setValues([['san_pham', 'mo_ta', 'so_ngay_chuan_bi_truoc_ngay_di', 'ghi_chu (cắt hàng, ươm, nhập giỏ…)']]);
  }
  var v = sh.getDataRange().getDisplayValues(), map = {}, add = [];
  for (var i = 1; i < v.length; i++) if (v[i][0]) map[v[i][0].toUpperCase()] = Number(String(v[i][2]).replace(',', '.')) || 0;
  orders.forEach(function (o) { o.items.forEach(function (it) {
    var k = it.key.toUpperCase();
    if (!(k in map)) { map[k] = DH.DEFAULT_PREP; add.push([it.key, it.name, DH.DEFAULT_PREP, '']); }
  }); });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
  return map;
}

function dhProducts_(orders) {
  var m = {};
  orders.forEach(function (o) { o.items.forEach(function (it) { var k = it.key.toUpperCase(); if (!m[k]) m[k] = it; }); });
  return Object.keys(m).sort(function (a, b) { return a.localeCompare(b, 'vi', { numeric: true }); }).map(function (k) { return m[k]; });
}
function dhBoxes_(o) { return o.items.reduce(function (s, it) { return s + (it.per ? it.qty / it.per : 0); }, 0); }
function dhRound_(x) { return Math.round(x * 10) / 10; }

/* =============================== GHI TỔNG HỢP =============================== */
function dhWriteSummary_(ss, src, orders, prods, prep, issues, skipped) {
  var pIdx = {}; prods.forEach(function (p, i) { pIdx[p.key.toUpperCase()] = i; });
  var head = prods.map(function (p) { return p.key + (p.name ? ' – ' + p.name : '') + (p.unit ? ' (' + p.unit + ')' : ''); });
  var today = dhToday_();

  var byDay = {};
  orders.forEach(function (o) {
    if (!o.ship) return;
    var k = o.ship.getTime(), d = byDay[k] = byDay[k] || { date: o.ship, n: 0, qty: prods.map(function () { return 0; }), box: 0, d2: 0 };
    d.n++; if (o.days >= 2) d.d2++;
    o.items.forEach(function (it) { d.qty[pIdx[it.key.toUpperCase()]] += it.qty; });
    d.box += dhBoxes_(o);
  });
  var days = Object.keys(byDay).sort().map(function (k) { return byDay[k]; });

  // Lịch cắt theo NGÀY ĐI GỐC: đơn bị dời (trễ xe) dùng hàng đã cắt, không cộng vào ngày mới
  var prepRows = {};
  orders.forEach(function (o) {
    var sd = o.shipOrig || o.ship; if (!sd) return;
    o.items.forEach(function (it) {
      var i = pIdx[it.key.toUpperCase()], p = prods[i], L = prep[p.key.toUpperCase()] || 0, pd = dhAdd_(sd, -L), k = pd.getTime() + '|' + i;
      var e = prepRows[k] = prepRows[k] || { date: pd, p: p, qty: 0, shipMap: {}, L: L };
      e.qty += it.qty; e.shipMap[dhFmt_(sd).slice(0, 5)] = 1;
    });
  });
  Object.keys(prepRows).forEach(function (k) { prepRows[k].ship = Object.keys(prepRows[k].shipMap); });
  var prepList = Object.keys(prepRows).map(function (k) { return prepRows[k]; })
    .sort(function (a, b) { return a.date - b.date || a.p.key.localeCompare(b.p.key, 'vi', { numeric: true }); });

  var byCar = {};
  orders.forEach(function (o) {
    if (!o.ship) return;
    var k = o.ship.getTime() + '|' + dhNorm_(o.carrier || '(chưa có nhà xe)');
    var c = byCar[k] = byCar[k] || { date: o.ship, car: o.carrier || '(chưa có nhà xe)', n: 0, box: 0, cod: 0 };
    c.n++; c.box += dhBoxes_(o); c.cod += dhMoney_(o.remain);
  });
  var carList = Object.keys(byCar).map(function (k) { return byCar[k]; }).sort(function (a, b) { return a.date - b.date || b.box - a.box; });

  var W = Math.max(8, 3 + prods.length + 2), rows = [], st = [];
  function P(a, s) { a = a.slice(); while (a.length < W) a.push(''); rows.push(a.slice(0, W)); st.push(s || ''); }
  var first = days.length ? days[0].date : null;

  P(['TỔNG HỢP ĐI HÀNG & CHUẨN BỊ SẢN PHẨM'], 'title');
  P(['Cập nhật ' + Utilities.formatDate(new Date(), DH.TZ, 'HH:mm dd/MM/yyyy') + ' · Nguồn: ' + (src.url ? 'file ngoài / ' : 'file này / ') + src.tab +
     ' · ' + orders.length + ' đơn cần đi, bỏ qua ' + skipped.length + ' đơn hủy/trùng' +
     (first ? ' · Chuyến đầu ' + dhFmt_(first) + ' → hạn chốt ngày nhận dự kiến ' + dhFmt_(dhAdd_(first, -3)) : '')], 'note');
  P(['Ngày đi = Ngày nhận dự kiến − 2 ngày (đảo, Nghệ An trở ra Bắc, Hà Tĩnh → Đà Nẵng) hoặc − 1 ngày (Quảng Nam trở vào). Sửa ở tab ' + DH.RULES + '.'], 'note');
  P([]);

  P(['① SỐ LƯỢNG CẦN ĐI THEO NGÀY'], 'sec');
  P(['Ngày đi', 'Thứ', 'Số đơn'].concat(head).concat(['Tổng SL', 'Số thùng']), 'head');
  var tot = prods.map(function () { return 0; }), totN = 0, totB = 0;
  days.forEach(function (d) {
    var s = d.qty.reduce(function (a, b) { return a + b; }, 0);
    d.qty.forEach(function (q, i) { tot[i] += q; }); totN += d.n; totB += d.box;
    P([dhFmt_(d.date), DH_DOW[d.date.getDay()], d.n].concat(d.qty.map(function (q) { return q || ''; })).concat([s, Math.ceil(d.box)]),
      d.date.getTime() === today.getTime() ? 'today' : (d.date < today ? 'past' : ''));
  });
  P(['TỔNG', '', totN].concat(tot).concat([tot.reduce(function (a, b) { return a + b; }, 0), Math.ceil(totB)]), 'total');
  P([]);

  P(['② LỊCH CHUẨN BỊ / CẮT HÀNG  (ngày cắt = ngày đi − số ngày chuẩn bị ở tab ' + DH.PREP + ')'], 'sec');
  P(['Ngày cắt', 'Thứ', 'Sản phẩm', 'Số lượng', 'Cho chuyến ngày', 'Trước (ngày)', 'Lưu ý'], 'head');
  prepList.forEach(function (e) {
    var late = e.date < today ? '⚠ đã qua ngày cắt' : (first && e.date < dhAdd_(first, -3) ? '⚠ trước hạn chốt ngày nhận' : '');
    P([dhFmt_(e.date), DH_DOW[e.date.getDay()], e.p.key + (e.p.name ? ' – ' + e.p.name : ''), e.qty + (e.p.unit ? ' ' + e.p.unit : ''), e.ship.join(', '), e.L, late],
      late ? 'warn' : (e.date.getTime() === today.getTime() ? 'today' : ''));
  });
  P([]);

  P(['③ THEO NHÀ XE (để điều phối báo xe)'], 'sec');
  P(['Ngày đi', 'Thứ', 'Nhà xe', 'Số đơn', 'Số thùng', 'COD cần thu (đ)'], 'head');
  carList.forEach(function (c) { P([dhFmt_(c.date), DH_DOW[c.date.getDay()], c.car, c.n, Math.ceil(c.box), c.cod || '']); });
  P([]);

  P(['④ CẦN KIỂM TRA TRƯỚC KHI XUẤT (' + issues.length + ')'], 'sec');
  P(['ID', 'Người nhận', 'Vấn đề', 'Địa chỉ / chi tiết'], 'head');
  issues.forEach(function (x) { P(x.slice(0, 4), 'warn'); });
  if (skipped.length) {
    P([]);
    P(['⑤ ĐƠN BỎ QUA (hủy / trùng / đã giao)'], 'sec');
    P(['ID', 'Người nhận', 'Lý do', 'Địa chỉ'], 'head');
    skipped.forEach(function (o) { P([o.id, o.name, o.skip, o.addr], 'past'); });
  }

  var sh = ss.getSheetByName(DH.OUT) || ss.insertSheet(DH.OUT, 0);
  sh.clear();
  sh.getRange(1, 1, rows.length, W).setValues(rows);
  dhStyle_(sh, st, W);
  sh.setColumnWidth(1, 95); sh.setColumnWidth(2, 45); sh.setColumnWidth(3, 170);
  for (var c = 4; c <= W; c++) sh.setColumnWidth(c, 110);
}

/* =============================== TAB TỪNG NGÀY =============================== */
function dhWriteDayTabs_(ss, orders, prods) {
  xoaTabDiCu();
  var byDay = {};
  orders.forEach(function (o) { if (o.ship) (byDay[o.ship.getTime()] = byDay[o.ship.getTime()] || []).push(o); });
  var keys = Object.keys(byDay).sort(), W = 11;
  keys.forEach(function (k, idx) {
    var list = byDay[k], d = new Date(Number(k)), rows = [], st = [];
    function P(a, s) { a = a.slice(); while (a.length < W) a.push(''); rows.push(a.slice(0, W)); st.push(s || ''); }
    var boxes = list.reduce(function (s, o) { return s + dhBoxes_(o); }, 0);
    P(['HÀNG ĐI NGÀY ' + dhFmt_(d) + ' (' + DH_DOW[d.getDay()] + ') – ' + list.length + ' đơn – ~' + Math.ceil(boxes) + ' thùng'], 'title');
    var sum = {};
    list.forEach(function (o) { o.items.forEach(function (it) { var kk = it.key + (it.name ? ' – ' + it.name : ''); sum[kk] = (sum[kk] || 0) + it.qty; }); });
    P(['Cần đóng: ' + Object.keys(sum).sort(function (a, b) { return a.localeCompare(b, 'vi', { numeric: true }); }).map(function (kk) { return kk + ': ' + sum[kk]; }).join('  ·  ')], 'note');
    P([]);
    var cars = {};
    var carName = {};
    list.forEach(function (o) { var c = dhNorm_(o.carrier || '(chưa có nhà xe)'); carName[c] = carName[c] || o.carrier || '(chưa có nhà xe)'; (cars[c] = cars[c] || []).push(o); });
    Object.keys(cars).sort(function (a, b) { return cars[b].length - cars[a].length; }).forEach(function (c) {
      var L = cars[c], bx = L.reduce(function (s, o) { return s + dhBoxes_(o); }, 0), cod = L.reduce(function (s, o) { return s + dhMoney_(o.remain); }, 0);
      P(['NHÀ XE: ' + carName[c] + '  –  ' + L.length + ' đơn, ~' + Math.ceil(bx) + ' thùng' + (cod ? ', COD ' + cod.toLocaleString('vi-VN') + ' đ' : '')], 'sec');
      P(['STT', 'ID', 'Người nhận', 'SĐT', 'Địa chỉ', 'Nhận dự kiến', 'Sản phẩm', 'Số thùng', 'COD', 'Ghi chú', 'Đã đóng ✓'], 'head');
      L.sort(function (a, b) { return a.eta - b.eta; }).forEach(function (o, i) {
        P([i + 1, o.id, o.name, o.phone, o.addr, dhFmt_(o.eta), o.items.map(function (it) { return it.key + (it.name ? ' ' + it.name : '') + ' x ' + it.qty; }).join('\n'),
           dhRound_(dhBoxes_(o)), o.remain, [o.carChanged ? '[đổi xe, gốc: ' + o.carrierOrig + ']' : '', o.moved ? '[dời từ ' + dhFmt_(o.shipOrig).slice(0, 5) + ', khách nhận ' + dhFmt_(o.eta).slice(0, 5) + ']' : '', o.notes].filter(String).join(' '), '']);
      });
      P([]);
    });
    var name = DH.DAY_PREFIX + dhFmt_(d).slice(0, 5);
    var sh = ss.insertSheet(name, 1 + idx);
    sh.getRange(1, 1, rows.length, W).setValues(rows);
    dhStyle_(sh, st, W);
    [40, 70, 150, 100, 320, 95, 210, 70, 100, 160, 75].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    sh.getRange(1, 1, rows.length, W).setVerticalAlignment('top');
    sh.getRange(1, 5, rows.length, 1).setWrap(true); sh.getRange(1, 7, rows.length, 1).setWrap(true);
  });
  return keys.length;
}

/* =============================== TIỆN ÍCH =============================== */
function dhStyle_(sh, st, W) {
  // Định dạng gộp 1 lần cho cả bảng (nhanh dù có hàng trăm dòng)
  var n = st.length; if (!n) return;
  var bg = [], fc = [], fw = [], fs = [], fst = [];
  var M = { title: [null, '#000000', 'bold', 14, 'normal'], note: [null, '#667085', 'normal', 10, 'italic'],
            sec: ['#0f766e', '#ffffff', 'bold', 10, 'normal'], head: ['#e6f4f2', '#000000', 'bold', 10, 'normal'],
            total: ['#f2f4f7', '#000000', 'bold', 10, 'normal'], today: ['#fff4d6', '#000000', 'bold', 10, 'normal'],
            warn: ['#fff4d6', '#000000', 'normal', 10, 'normal'], past: [null, '#98a2b3', 'normal', 10, 'normal'] };
  var D = [null, '#000000', 'normal', 10, 'normal'];
  for (var i = 0; i < n; i++) {
    var f = M[st[i]] || D, r = function (v) { var a = []; for (var j = 0; j < W; j++) a.push(v); return a; };
    bg.push(r(f[0])); fc.push(r(f[1])); fw.push(r(f[2])); fs.push(r(f[3])); fst.push(r(f[4]));
  }
  var rg = sh.getRange(1, 1, n, W);
  rg.setBackgrounds(bg).setFontColors(fc).setFontWeights(fw).setFontSizes(fs).setFontStyles(fst);
  rg.setWraps(st.map(function (s) { var a = []; for (var j = 0; j < W; j++) a.push(s === 'head'); return a; }));
}
function dhNorm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();
}
function dhDate_(s) {
  var m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
}
function dhAdd_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function dhFmt_(d) { if (!d) return ''; var z = function (n) { return (n < 10 ? '0' : '') + n; }; return z(d.getDate()) + '/' + z(d.getMonth() + 1) + '/' + d.getFullYear(); }
function dhToday_() { var t = new Date(); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); }
function dhMoney_(s) { var n = Number(String(s || '').replace(/[^\d]/g, '')); return isNaN(n) ? 0 : n; }

/* ---------------- Hoạt động mẫu để demo có sẵn trạng thái ---------------- */
function demoSeedActivity() {
  try {
    var dp = { u: 'dieuphoi', p: '1234' }, kho = { u: 'kho', p: '1111' };
    var D = getDiHangData(dp);
    if (!D.days.length) return;
    D.days[0].orders.forEach(function (o) { setPacked(o.id, true, kho); });
    if (D.days[1]) D.days[1].orders.slice(0, Math.ceil(D.days[1].orders.length / 2)).forEach(function (o) { setPacked(o.id, true, kho); });
    if (D.days[1] && D.days[1].orders.length > 3) {
      var nd = new Date(D.days[1].t); nd.setDate(nd.getDate() + 1);
      setAdjust([D.days[1].orders[D.days[1].orders.length - 1].id], { ship: demoFmt(nd), reason: 'Trễ xe' }, dp);
      var o4 = D.days[1].orders[D.days[1].orders.length - 2], other = (D.carriers || []).filter(function (c) { return c !== o4.carrier; })[0];
      if (other) setAdjust([o4.id], { carrier: other, reason: 'Xe gốc hết chỗ' }, dp);
    }
  } catch (e) { if (window.console) console.warn('seed', e); }
}

/* ---------------- Khởi động ---------------- */
if (!demoLoad()) { demoGenerate(); demoSeedActivity(); demoSave(); }

/* ---------------- google.script.run giả lập ---------------- */
var DEMO_API = { getDiHangData: getDiHangData, setAdjust: setAdjust, clearAdjust: clearAdjust, setPacked: setPacked, login: login, getLog: getLog };
var DEMO_WRITES = { setAdjust: 1, clearAdjust: 1, setPacked: 1, login: 1 };
function demoRunner(ok, ko) {
  var r = { withSuccessHandler: function (f) { return demoRunner(f, ko); }, withFailureHandler: function (f) { return demoRunner(ok, f); } };
  Object.keys(DEMO_API).forEach(function (k) {
    r[k] = function () {
      var args = Array.prototype.slice.call(arguments);
      setTimeout(function () {
        var res;
        try { res = DEMO_API[k].apply(null, JSON.parse(JSON.stringify(args))); if (DEMO_WRITES[k]) demoSave(); }
        catch (e) { if (ko) ko(e); else if (window.console) console.error(e); return; }
        if (ok) ok(res === undefined ? res : JSON.parse(JSON.stringify(res)));
      }, k === 'getDiHangData' ? 180 : 90);
    };
  });
  return r;
}
window.google = { script: { run: demoRunner(null, null) } };
