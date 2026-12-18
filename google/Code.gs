/* ===== CẤU HÌNH: chỉ cần điền CLIENT_ID (Google OAuth Client ID) trước khi chạy caiDat ===== */
const CLIENT_ID_MAC_DINH = '';
const APP_URL_MAC_DINH = 'https://thangvuong26012002-ship-it.github.io/thangvuongquanlyqs/claim/';

/**
 * MÁY CHỦ VĂN PHÒNG KHỐI LƯỢNG – Google Apps Script
 * Dự án Apps Script đứng riêng (script.google.com). Lần cài đặt đầu, caiDat() tự tạo file dữ liệu (Google Sheet ẩn
 * trong Drive của người cài) – mọi quản lý sau đó làm trên trang web, không cần mở file này:
 *  - kiểm tra người đăng nhập bằng Google (ID token) và vai trò trong tab NguoiDung;
 *  - chỉ đúng vai trò mới duyệt được đúng bàn; mọi thao tác ghi vào tab NhatKy;
 *  - lưu hồ sơ, file Excel kết quả vào Google Drive; gửi email báo bàn kế tiếp.
 * Cài lần đầu: chạy hàm caiDat() một lần, rồi Triển khai → Ứng dụng web
 * (Thực thi với tư cách: Tôi; Ai có quyền truy cập: Bất kỳ ai).
 */

const GATES = ['KSKL', 'TRUONGQS', 'TVGS', 'CDT'];
const ROLE_NAME = { KSKL: 'Kỹ sư khối lượng', TRUONGQS: 'Trưởng QS', TVGS: 'Tư vấn giám sát', CDT: 'Chủ đầu tư / Ban QLDA', ADMIN: 'Quản trị' };
const TABS = {
  NguoiDung: ['email', 'ho_ten', 'vai_tro', 'hoat_dong', 'ghi_chu'],
  HoSo: ['id', 'dot', 'file', 'block', 'tang', 'trang_thai', 'dang_o', 'phien_ban', 'tao_boi', 'tao_luc', 'cap_nhat', 'tong_ky', 'tong_dn', 'excel_url', 'json'],
  NhatKy: ['thoi_gian', 'ho_so', 'phien_ban', 'hanh_dong', 'vai_tro', 'email', 'y_kien'],
  HopDong: ['ma', 'ten', 'dvt', 'kl_hd', 'don_gia', 'lk_truoc', 'ky_nay', 'nguon'],
  Dot: ['dot', 'trang_thai', 'chot_luc', 'chot_boi', 'ghi_chu'],
  QuyTac: ['key', 'ma', 'ten', 'nguoi', 'luc', 'so_lan'],
  BBNT: ['ma_bbnt', 'block', 'tang', 'cong_viec', 'ngay_ky', 'trang_thai', 'file_url', 'ghi_chu']
};

/* ---------- cài đặt lần đầu ---------- */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const a = SpreadsheetApp.getActive();
  if (a) return a;
  throw new Error('Máy chủ chưa cài đặt: chạy hàm caiDat trong trình soạn Apps Script');
}
function caiDat() {
  const props0 = PropertiesService.getScriptProperties();
  let ss = null;
  try { ss = props0.getProperty('SHEET_ID') ? SpreadsheetApp.openById(props0.getProperty('SHEET_ID')) : SpreadsheetApp.getActive(); } catch (e) {}
  if (!ss) { ss = SpreadsheetApp.create('Văn phòng khối lượng – dữ liệu (không sửa tay)'); props0.setProperty('SHEET_ID', ss.getId()); }
  Object.keys(TABS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) props.setProperty('FOLDER_ID', DriveApp.createFolder('Văn phòng khối lượng – Hồ sơ').getId());
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  const nd = ss.getSheetByName('NguoiDung');
  const has = nd.getLastRow() > 1 && nd.getRange(2, 1, nd.getLastRow() - 1, 1).getValues().some(r => String(r[0]).toLowerCase() === me);
  if (!has) nd.appendRow([me, 'Quản trị', 'ADMIN,KSKL', true, 'tạo khi cài đặt']);
  if (!props.getProperty('CLIENT_ID') && CLIENT_ID_MAC_DINH) props.setProperty('CLIENT_ID', CLIENT_ID_MAC_DINH);
  if (!props.getProperty('APP_URL')) props.setProperty('APP_URL', APP_URL_MAC_DINH);
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  Logger.log('Xong. Quản trị: ' + me + '. CLIENT_ID: ' + (props.getProperty('CLIENT_ID') || 'CHƯA CÓ – điền CLIENT_ID_MAC_DINH ở đầu file rồi chạy lại caiDat') + '. Tiếp theo: Triển khai → Ứng dụng web.');
}

/* ---------- cổng web ---------- */
function doGet() {
  return out_({ ok: true, data: { ten: 'Máy chủ Văn phòng khối lượng', luc: new Date().toISOString() } });
}
function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'Yêu cầu không đúng định dạng' }); }
  try {
    const me = auth_(req.token);
    const fn = API[req.action];
    if (!fn) throw new Error('Không có thao tác: ' + req.action);
    return out_({ ok: true, data: fn(me, req) });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- xác thực Google ---------- */
function auth_(token) {
  if (!token) throw new Error('Chưa đăng nhập');
  const cid = PropertiesService.getScriptProperties().getProperty('CLIENT_ID') || CLIENT_ID_MAC_DINH;
  if (!cid) throw new Error('Máy chủ chưa đặt CLIENT_ID');
  const cache = CacheService.getScriptCache();
  const key = 'tk_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  let email = cache.get(key);
  if (!email) {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Phiên đăng nhập hết hạn, đăng nhập lại');
    const t = JSON.parse(r.getContentText());
    if (t.aud !== cid) throw new Error('Mã đăng nhập không dành cho ứng dụng này');
    if (String(t.email_verified) !== 'true') throw new Error('Email Google chưa xác minh');
    if (+t.exp * 1000 < Date.now()) throw new Error('Phiên đăng nhập hết hạn, đăng nhập lại');
    email = String(t.email).toLowerCase();
    cache.put(key, email, Math.max(60, Math.min(3000, +t.exp - Math.floor(Date.now() / 1000) - 30)));
  }
  const u = rows_('NguoiDung').find(x => String(x.email).toLowerCase() === email);
  if (!u) throw new Error('Tài khoản ' + email + ' chưa được cấp quyền. Nhờ quản trị thêm ở mục Quản trị trên trang.');
  if (String(u.hoat_dong).toUpperCase() === 'FALSE') throw new Error('Tài khoản ' + email + ' đã bị khoá. Liên hệ quản trị.');
  return { email, ten: u.ho_ten || email, roles: String(u.vai_tro || '').toUpperCase().split(/[,; ]+/).filter(Boolean) };
}
const has_ = (me, role) => me.roles.indexOf(role) >= 0;
const ROLES_OK = ['KSKL', 'TRUONGQS', 'TVGS', 'CDT', 'ADMIN'];
function opt_(k) { return String(PropertiesService.getScriptProperties().getProperty(k) || ''); }

/* ---------- đọc ghi sheet ---------- */
function sh_(name) {
  const ss = ss_(); let sh = ss.getSheetByName(name);
  if (!sh && TABS[name]) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]); sh.setFrozenRows(1); }
  return sh;
}
function rows_(name) {
  const sh = sh_(name); if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function put_(name, row, obj) {
  const sh = sh_(name), h = TABS[name], vals = [h.map(k => obj[k] === undefined ? '' : obj[k])];
  if (row) sh.getRange(row, 1, 1, h.length).setValues(vals); else sh.appendRow(vals[0]);
}
function log_(id, pb, act, role, me, yk) { put_('NhatKy', 0, { thoi_gian: new Date(), ho_so: id, phien_ban: pb, hanh_dong: act, vai_tro: role, email: me.email, y_kien: yk || '' }); }
function withLock_(f) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return f(); } finally { l.releaseLock(); } }
function dotClosed_(dot) { return rows_('Dot').some(d => +d.dot === +dot && String(d.trang_thai).toUpperCase() === 'CHOT'); }
function pub_(h) {
  let j = {}; try { j = JSON.parse(h.json || '{}'); } catch (e) {}
  return { id: h.id, dot: +h.dot, file: h.file, block: h.block, tang: h.tang, trang_thai: h.trang_thai, dang_o: h.dang_o, phien_ban: +h.phien_ban || 1,
    tao_boi: h.tao_boi, tao_luc: h.tao_luc, cap_nhat: h.cap_nhat, tong_ky: +h.tong_ky || 0, tong_dn: +h.tong_dn || 0, excel_url: h.excel_url, data: j };
}

/* ---------- email ---------- */
function notify_(role, subject, body) {
  try {
    const to = rows_('NguoiDung').filter(u => String(u.hoat_dong).toUpperCase() !== 'FALSE' && String(u.vai_tro).toUpperCase().split(/[,; ]+/).indexOf(role) >= 0).map(u => u.email).filter(Boolean);
    if (!to.length) return;
    const url = PropertiesService.getScriptProperties().getProperty('APP_URL') || '';
    MailApp.sendEmail({ to: to.join(','), subject: '[Văn phòng KL] ' + subject, body: body + (url ? '\n\nMở trang: ' + url : '') + '\n\n(Email tự động)' });
  } catch (e) { /* hết hạn mức email thì bỏ qua, không chặn luồng duyệt */ }
}

/* ---------- các thao tác ---------- */
const API = {
  /** Thông tin người đăng nhập, dữ liệu hợp đồng, các đợt và hồ sơ */
  bootstrap(me) {
    return {
      me,
      contract: rows_('HopDong').map(r => ({ c: String(r.ma), n: r.ten, u: r.dvt, hd: +r.kl_hd || 0, g: +r.don_gia || 0, tr: +r.lk_truoc || 0, ky: +r.ky_nay || 0, nt: true })),
      contractSrc: (rows_('HopDong')[0] || {}).nguon || '',
      dots: rows_('Dot').map(d => ({ dot: +d.dot, trang_thai: d.trang_thai, chot_luc: d.chot_luc, chot_boi: d.chot_boi })),
      list: rows_('HoSo').filter(h => h.trang_thai !== 'HUY').map(pub_),
      rules: rows_('QuyTac').filter(r => r.key).map(r => ({ key: String(r.key), ma: String(r.ma || '') })),
      log: rows_('NhatKy').slice(-400).map(l => ({ t: l.thoi_gian, id: l.ho_so, pb: l.phien_ban, a: l.hanh_dong, r: l.vai_tro, e: l.email, y: l.y_kien }))
    };
  },

  /** Kỹ sư KL nộp hồ sơ sau khi đã rà bảng bóc và khớp BOQ (là bước duyệt của bàn KSKL) */
  submit(me, req) {
    if (!has_(me, 'KSKL')) throw new Error('Chỉ Kỹ sư khối lượng được nộp hồ sơ');
    const d = req.dossier || {}, dot = +d.dot;
    if (!dot || !d.file) throw new Error('Thiếu đợt hoặc tên bản vẽ');
    if (dotClosed_(dot)) throw new Error('Đợt ' + dot + ' đã chốt, không nộp thêm được');
    return withLock_(() => {
      const all = rows_('HoSo');
      let h = d.id ? all.find(x => x.id === d.id) : null;
      if (h && h.trang_thai !== 'TRA_LAI') throw new Error('Hồ sơ ' + h.id + ' đang ' + h.trang_thai + ', không nộp lại được');
      const dup = all.find(x => +x.dot === dot && x.file === d.file && x.trang_thai !== 'HUY' && x.trang_thai !== 'TRA_LAI' && (!h || x.id !== h.id));
      if (dup) throw new Error('Bản vẽ này đã có hồ sơ ' + dup.id + ' ở đợt ' + dot);
      const id = h ? h.id : 'HS' + dot + '-' + ('00' + (1 + all.filter(x => +x.dot === dot).length)).slice(-3);
      const pb = h ? (+h.phien_ban || 1) + 1 : 1;
      let url = h ? h.excel_url : '';
      if (req.excel && req.excelName) url = saveFile_(dot, id + '_v' + pb + '_' + req.excelName, req.excel);
      let json = JSON.stringify(d.data || {});
      if (json.length > 45000) { const x = d.data || {}; if (x.res) x.res.warn = []; json = JSON.stringify(x).slice(0, 45000); }
      const now = new Date();
      const obj = { id, dot, file: d.file, block: d.block || '', tang: d.tang || '', trang_thai: 'CHO_DUYET', dang_o: 'TRUONGQS', phien_ban: pb,
        tao_boi: me.email, tao_luc: h ? h.tao_luc : now, cap_nhat: now, tong_ky: +d.tong_ky || 0, tong_dn: +d.tong_dn || 0, excel_url: url, json };
      put_('HoSo', h ? h._row : 0, obj);
      log_(id, pb, pb > 1 ? 'NOP_LAI' : 'NOP', 'KSKL', me, req.yKien || '');
      log_(id, pb, 'DUYET', 'KSKL', me, req.yKien || '');
      notify_('TRUONGQS', 'Hồ sơ ' + id + ' chờ Trưởng QS kiểm tra', id + ' · ' + d.file + '\nĐợt ' + dot + ' · đề nghị ' + Math.round(+d.tong_dn || 0).toLocaleString('vi-VN') + ' đ\nNgười nộp: ' + me.ten);
      return pub_(Object.assign({}, obj));
    });
  },

  /** Duyệt hoặc trả lại ở bàn hiện tại – máy chủ kiểm tra đúng vai trò */
  decide(me, req) {
    return withLock_(() => {
      const h = rows_('HoSo').find(x => x.id === req.id);
      if (!h) throw new Error('Không thấy hồ sơ ' + req.id);
      if (h.trang_thai !== 'CHO_DUYET') throw new Error('Hồ sơ ' + h.id + ' không ở trạng thái chờ duyệt');
      if (+req.phien_ban && +req.phien_ban !== +h.phien_ban) throw new Error('Hồ sơ đã được nộp lại phiên bản mới, tải lại trang');
      const role = h.dang_o;
      if (!has_(me, role)) throw new Error('Bàn này của ' + ROLE_NAME[role] + '; tài khoản của bạn không có vai trò đó');
      const tach = opt_('TACH_NHIEM_VU').toUpperCase() === 'TRUE';
      if (tach && h.tao_boi === me.email) throw new Error('Người nộp không được tự duyệt bàn ' + ROLE_NAME[role] + ' (đang bật TACH_NHIEM_VU)');
      const yk = String(req.yKien || '').trim();
      h.cap_nhat = new Date();
      if (!req.ok) {
        if (!yk) throw new Error('Trả lại phải ghi lý do');
        h.trang_thai = 'TRA_LAI'; h.dang_o = 'KSKL';
        put_('HoSo', h._row, h); log_(h.id, h.phien_ban, 'TRA_LAI', role, me, yk);
        notify_('KSKL', 'Hồ sơ ' + h.id + ' bị ' + ROLE_NAME[role] + ' trả lại', h.id + ' · ' + h.file + '\nLý do: ' + yk);
        return pub_(h);
      }
      const i = GATES.indexOf(role);
      if (i === GATES.length - 1) { h.trang_thai = 'XONG'; h.dang_o = ''; } else h.dang_o = GATES[i + 1];
      put_('HoSo', h._row, h); log_(h.id, h.phien_ban, 'DUYET', role, me, yk);
      if (h.trang_thai === 'XONG') notify_('KSKL', 'Hồ sơ ' + h.id + ' đã được CĐT duyệt', h.id + ' · ' + h.file);
      else notify_(h.dang_o, 'Hồ sơ ' + h.id + ' chờ ' + ROLE_NAME[h.dang_o], h.id + ' · ' + h.file + '\nĐã qua: ' + ROLE_NAME[role] + ' (' + me.ten + ')');
      return pub_(h);
    });
  },

  /** Huỷ hồ sơ: quản trị, hoặc người nộp khi hồ sơ đang bị trả lại */
  remove(me, req) {
    return withLock_(() => {
      const h = rows_('HoSo').find(x => x.id === req.id);
      if (!h) throw new Error('Không thấy hồ sơ ' + req.id);
      if (h.trang_thai === 'XONG' && !has_(me, 'ADMIN')) throw new Error('Hồ sơ đã duyệt, chỉ quản trị được huỷ');
      if (!has_(me, 'ADMIN') && !(h.tao_boi === me.email && h.trang_thai === 'TRA_LAI')) throw new Error('Chỉ quản trị, hoặc người nộp khi hồ sơ bị trả lại, được huỷ');
      if (dotClosed_(h.dot)) throw new Error('Đợt đã chốt, không huỷ được');
      h.trang_thai = 'HUY'; h.dang_o = ''; h.cap_nhat = new Date();
      put_('HoSo', h._row, h); log_(h.id, h.phien_ban, 'HUY', 'ADMIN', me, req.yKien || '');
      return true;
    });
  },

  /** Chốt đợt: khối lượng đã duyệt của đợt thành lũy kế nền cho đợt sau */
  chotDot(me, req) {
    if (!has_(me, 'ADMIN') && !has_(me, 'CDT')) throw new Error('Chỉ quản trị hoặc CĐT được chốt đợt');
    const dot = +req.dot;
    return withLock_(() => {
      if (rows_('HoSo').some(h => +h.dot === dot && h.trang_thai === 'CHO_DUYET')) throw new Error('Còn hồ sơ đợt ' + dot + ' đang chờ duyệt');
      const d = rows_('Dot').find(x => +x.dot === dot);
      const obj = { dot, trang_thai: 'CHOT', chot_luc: new Date(), chot_boi: me.email, ghi_chu: req.ghiChu || '' };
      put_('Dot', d ? d._row : 0, obj); log_('DOT-' + dot, '', 'CHOT_DOT', has_(me, 'CDT') ? 'CDT' : 'ADMIN', me, req.ghiChu || '');
      return obj;
    });
  },

  /** Agent Khớp BOQ học lựa chọn của Kỹ sư KL */
  learn(me, req) {
    if (!has_(me, 'KSKL') && !has_(me, 'ADMIN')) throw new Error('Chỉ Kỹ sư KL hoặc quản trị dạy agent');
    const list = (req.rules || []).slice(0, 200);
    return withLock_(() => {
      const all = rows_('QuyTac');
      list.forEach(r => {
        const ex = all.find(x => String(x.key) === String(r.key));
        put_('QuyTac', ex ? ex._row : 0, { key: String(r.key), ma: String(r.ma || ''), ten: String(r.ten || ''), nguoi: me.email, luc: new Date(), so_lan: ex ? (+ex.so_lan || 1) + 1 : 1 });
      });
      if (list.length) log_('AGENT', '', 'DAY_AGENT', 'KSKL', me, list.map(r => r.ten + ' → ' + (r.ma || 'không đưa vào')).join('; ').slice(0, 400));
      return list.length;
    });
  },
  unlearn(me, req) {
    if (!has_(me, 'KSKL') && !has_(me, 'ADMIN')) throw new Error('Chỉ Kỹ sư KL hoặc quản trị');
    return withLock_(() => {
      const ex = rows_('QuyTac').find(x => String(x.key) === String(req.key));
      if (ex) { sh_('QuyTac').deleteRow(ex._row); log_('AGENT', '', 'QUEN_QUY_TAC', 'KSKL', me, String(req.key).slice(0, 200)); }
      return !!ex;
    });
  },

  /** Quản trị: danh sách người dùng, cài đặt, nhật ký đầy đủ */
  adminData(me) {
    if (!has_(me, 'ADMIN')) throw new Error('Chỉ quản trị');
    return {
      users: rows_('NguoiDung').map(u => ({ email: String(u.email).toLowerCase(), ten: u.ho_ten, roles: String(u.vai_tro || '').toUpperCase().split(/[,; ]+/).filter(Boolean), active: String(u.hoat_dong).toUpperCase() !== 'FALSE', note: u.ghi_chu })),
      options: { TACH_NHIEM_VU: opt_('TACH_NHIEM_VU').toUpperCase() === 'TRUE', APP_URL: opt_('APP_URL') },
      log: rows_('NhatKy').slice(-2000).reverse().map(l => ({ t: l.thoi_gian, id: l.ho_so, pb: l.phien_ban, a: l.hanh_dong, r: l.vai_tro, e: l.email, y: l.y_kien })),
      dataUrl: ss_().getUrl()
    };
  },
  /** Thêm hoặc sửa người dùng (vai trò, tên, khoá/mở) */
  userSave(me, req) {
    if (!has_(me, 'ADMIN')) throw new Error('Chỉ quản trị được quản lý người dùng');
    const u = req.user || {}, email = String(u.email || '').trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email không hợp lệ');
    const roles = (u.roles || []).map(r => String(r).toUpperCase()).filter(r => ROLES_OK.indexOf(r) >= 0);
    if (!roles.length) throw new Error('Chọn ít nhất một vai trò');
    if (email === me.email && (roles.indexOf('ADMIN') < 0 || u.active === false)) throw new Error('Không tự bỏ quyền quản trị hoặc tự khoá tài khoản của mình');
    return withLock_(() => {
      const ex = rows_('NguoiDung').find(x => String(x.email).toLowerCase() === email);
      put_('NguoiDung', ex ? ex._row : 0, { email, ho_ten: String(u.ten || '').trim() || email, vai_tro: roles.join(','), hoat_dong: u.active !== false, ghi_chu: ex ? ex.ghi_chu : 'thêm từ trang web' });
      log_('NGUOIDUNG', '', ex ? 'SUA_NGUOI_DUNG' : 'THEM_NGUOI_DUNG', 'ADMIN', me, email + ' → ' + roles.join(',') + (u.active === false ? ' (khoá)' : ''));
      return true;
    });
  },
  /** Bật/tắt tuỳ chọn */
  setOption(me, req) {
    if (!has_(me, 'ADMIN')) throw new Error('Chỉ quản trị');
    const k = String(req.key || '');
    if (['TACH_NHIEM_VU', 'APP_URL'].indexOf(k) < 0) throw new Error('Tuỳ chọn không hợp lệ');
    PropertiesService.getScriptProperties().setProperty(k, String(req.value));
    log_('CAIDAT', '', 'DOI_CAI_DAT', 'ADMIN', me, k + ' = ' + req.value);
    return true;
  },

  /** Nạp bảng khối lượng hợp đồng (lũy kế nền) – quản trị */
  seedContract(me, req) {
    if (!has_(me, 'ADMIN')) throw new Error('Chỉ quản trị được nạp dữ liệu hợp đồng');
    const rows = req.rows || [];
    if (!rows.length) throw new Error('Không có dữ liệu');
    return withLock_(() => {
      const sh = sh_('HopDong');
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
      sh.getRange(2, 1, rows.length, 8).setValues(rows.map(r => [r.c, r.n, r.u, +r.hd || 0, +r.g || 0, +r.tr || 0, +r.ky || 0, req.nguon || '']));
      log_('HOPDONG', '', 'NAP_HD', 'ADMIN', me, rows.length + ' hạng mục · ' + (req.nguon || ''));
      return rows.length;
    });
  }
};

function saveFile_(dot, name, b64) {
  const root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  const sub = root.getFoldersByName('Đợt ' + dot);
  const f = sub.hasNext() ? sub.next() : root.createFolder('Đợt ' + dot);
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', name);
  return f.createFile(blob).getUrl();
}
