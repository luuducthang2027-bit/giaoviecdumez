const SHEET_ID = '1dm9onUOfoSFuRyjTjnpw2VEPjTStcN_4Qqnvz4Su_do';
const COLS = {
  Tasks: ['id','title','assigneeId','priority','hubId','truck','deadline','progress','status','returning','notes','completedAt','updatedAt','notifiedAt','submittedAt','approvedBy'],
  Staff: ['id','fullname','role','zone','username','salt','hash','canTask','canTruck','phone'],
  Logs: ['id','timestamp','username','role','device','success'],
  History: ['id','taskId','at','by','kind','text']
};
// Quyền mặc định theo vai trò, dùng khi admin chưa chọn riêng cho từng người
const canTask_ = s => s.role === 'admin' || (s.canTask ? s.canTask === 'true' : ['deputy','warehouse_chief'].indexOf(s.role) >= 0);
const canTruck_ = s => s.role === 'admin' || (s.canTruck ? s.canTruck === 'true' : s.role === 'deputy');

// Đặt lại mật khẩu admin: ghi mật khẩu vào cột B dòng "admin" của tab "Phân quyền Tài khoản",
// chọn hàm datLaiAdmin rồi bấm Chạy. Mật khẩu không nằm trong mã nguồn.
function datLaiAdmin() {
  const tab = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Phân quyền Tài khoản');
  const dong = tab && tab.getDataRange().getDisplayValues().find(r => r[0].trim().toLowerCase() === 'admin');
  const matKhau = dong ? dong[1].trim() : '';
  if (matKhau.length < 8) throw new Error('Mật khẩu admin tối thiểu 8 ký tự');
  Object.keys(COLS).forEach(sheet_);
  const cu = read_('Staff').find(s => s.id === 'st_admin') || {fullname:'Quản trị Tổng kho', zone:'Port-au-Prince'};
  upsert_('Staff', withPassword_({id:'st_admin', fullname:cu.fullname, role:'admin', zone:cu.zone, username:'admin', phone:cu.phone}, matKhau));
  CacheService.getScriptCache().remove('fail_admin');
  const moi = read_('Staff').find(s => s.username === 'admin');
  Logger.log('Kiểm tra lại mật khẩu admin: ' + (!!moi && hash_(matKhau, moi.salt) === moi.hash ? 'ĐÚNG' : 'SAI'));
}

// Tự sinh mật khẩu admin mới, ghi vào ô mật khẩu dòng "admin" và xóa mật khẩu của các dòng còn lại
function taoMatKhauAdminMoi() {
  const tab = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Phân quyền Tài khoản');
  const rows = tab.getDataRange().getDisplayValues();
  const dau = rows.findIndex(r => r[1].trim() === 'Mật khẩu');
  const dong = rows.findIndex(r => r[0].trim().toLowerCase() === 'admin');
  if (dau < 0 || dong <= dau) throw new Error('Không tìm thấy cột Mật khẩu hoặc dòng admin');
  tab.getRange(dau + 2, 2, rows.length - dau - 1, 1).clearContent();
  tab.getRange(dong + 1, 2).setNumberFormat('@').setValue('Nc' + Utilities.getUuid().replace(/-/g, '').slice(0, 14));
  SpreadsheetApp.flush();
  datLaiAdmin();
}

function doGet() { return out_({status:'success', message:'API đang chạy'}); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return out_(Object.assign({status:'success'}, handle_(JSON.parse(e.postData.contents))));
  } catch (err) {
    return out_({status:'error', message:String(err.message || err)});
  } finally {
    lock.releaseLock();
  }
}

function handle_(p) {
  if (p.action === 'login') return login_(p);
  // phiên gắn với mật khẩu: đổi mật khẩu hoặc xóa người là phiên cũ hết hiệu lực
  const phien = p.token && CacheService.getScriptCache().get('ss_' + p.token);
  const me = phien && read_('Staff').find(s => phien === phien_(s));
  if (!me) throw new Error('AUTH');
  const isAdmin = me.role === 'admin', canTask = canTask_(me), canTruck = canTruck_(me);
  const need = ok => { if (!ok) throw new Error('Không đủ quyền'); };
  const d = p.data || {};
  switch (p.action) {
    case 'getAll': return all_(me);
    case 'upsertTask': {
      const old = read_('Tasks').find(t => t.id === d.id);
      let moi = d;
      if (!canTask) {
        need(old && (old.assigneeId === me.id || canTruck));
        if (old.status === 'completed') throw new Error('Việc đã được duyệt hoàn thành, không sửa được');
        moi = Object.assign({}, old);
        ['progress','status','returning','updatedAt'].forEach(k => moi[k] = d[k]);
        // Người không có quyền giao việc chỉ báo xong, việc chờ người có quyền duyệt
        if (Number(moi.progress) >= 100 || moi.status === 'completed' || moi.status === 'review') Object.assign(moi, {status:'review', progress:100, returning:false, completedAt:''});
      }
      if (moi.status === 'review') moi.submittedAt = old && old.status === 'review' && old.submittedAt ? old.submittedAt : new Date().toISOString();
      else if (moi.status === 'completed') {
        moi.submittedAt = (old && old.submittedAt) || moi.completedAt || new Date().toISOString();
        moi.approvedBy = old && old.status === 'completed' ? old.approvedBy : me.fullname;
      } else { moi.submittedAt = ''; moi.approvedBy = ''; }
      upsert_('Tasks', moi);
      lichSu_(old, moi, me);
      ghiViec_(moi, me);
      return {};
    }
    case 'reviewTask': {
      need(canTask);
      const t = read_('Tasks').find(x => x.id === d.id), lyDo = String(d.note || '').trim().slice(0, 500), gio = new Date().toISOString();
      if (!t || t.status !== 'review') throw new Error('Việc này không còn chờ duyệt');
      if (!d.ok && !lyDo) throw new Error('Cần ghi lý do trả lại');
      if (d.ok) Object.assign(t, {status:'completed', progress:100, completedAt:gio, approvedBy:me.fullname, updatedAt:gio});
      else Object.assign(t, {status:'in_progress', progress:90, completedAt:'', submittedAt:'', updatedAt:gio});
      upsert_('Tasks', t);
      nhatKy_(t.id, me, d.ok ? 'approve' : 'return', lyDo);
      ghiViec_(t, me);
      return {};
    }
    case 'comment': {
      const t = read_('Tasks').find(x => x.id === d.id), chu = String(d.text || '').trim().slice(0, 1000);
      need(t && (canTask || canTruck || t.assigneeId === me.id));
      if (!chu) throw new Error('Chưa nhập nội dung');
      nhatKy_(t.id, me, 'comment', chu);
      return {};
    }
    case 'deleteTask': need(canTask && d.id); remove_('Tasks', d.id);
      ['Lịch sử Công việc', 'Điều vận Xe'].forEach(x => catDong_(x, d.id, me));
      return {};
    case 'upsertStaff': {
      need(isAdmin);
      const list = read_('Staff'), old = list.find(s => s.id === d.id);
      const name = String(d.username || '').trim().toLowerCase();
      need(name);
      if (list.some(s => s.id !== d.id && s.username.toLowerCase() === name)) throw new Error('Tên đăng nhập đã tồn tại');
      const rec = {id:d.id, fullname:d.fullname, role:d.role, zone:d.zone, username:name,
        salt: old ? old.salt : '', hash: old ? old.hash : '',
        canTask: d.canTask === true, canTruck: d.canTruck === true, phone: String(d.phone || '').replace(/\D/g, '')};
      if (d.id === 'st_admin') { rec.role = 'admin'; rec.username = 'admin'; }
      if (d.password) {
        if (d.password.length < 8) throw new Error('Mật khẩu tối thiểu 8 ký tự');
        withPassword_(rec, d.password);
      } else if (!old) throw new Error('Thiếu mật khẩu');
      upsert_('Staff', rec);
      if (old && old.username !== rec.username) ghi_('Phân quyền Tài khoản', 'Tên đăng nhập', old.username, {'Trạng thái':'Đã xóa'}, true);
      ghiNguoi_(rec, !!d.password);
      return {};
    }
    case 'deleteStaff': {
      need(isAdmin && d.id !== 'st_admin');
      const bo = read_('Staff').find(s => s.id === d.id);
      remove_('Staff', d.id);
      if (bo) ghi_('Phân quyền Tài khoản', 'Tên đăng nhập', bo.username, {'Trạng thái':'Đã xóa'}, true);
      return {};
    }
    case 'syncAll': need(isAdmin); (p.tasks || []).forEach(t => upsert_('Tasks', t)); return {};
    case 'clearLogs': {
      need(isAdmin);
      const sh = sheet_('Logs');
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, COLS.Logs.length).clearContent();
      return {};
    }
    default: throw new Error('Yêu cầu không hợp lệ');
  }
}

const phien_ = s => s.id + '|' + String(s.hash).slice(0, 16);
function login_(p) {
  const name = String(p.username || '').trim().toLowerCase().slice(0, 50);
  const cache = CacheService.getScriptCache(), key = 'fail_' + name;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Sai quá 5 lần, thử lại sau 15 phút');
  const u = read_('Staff').find(s => s.username.toLowerCase() === name);
  const ok = !!u && hash_(String(p.password || ''), u.salt) === u.hash;
  upsert_('Logs', {id:'log_' + Utilities.getUuid(), timestamp:new Date().toISOString(), username:name,
    role: ok ? u.role : '-', device:String(p.device || '').slice(0, 100), success:ok});
  ghi_('Nhật ký Đăng nhập', 'Thời gian đăng nhập', ngay_(new Date(), 'yyyy-MM-dd HH:mm:ss'), {'Tên đăng nhập':name, 'Họ tên / Vị trí':u ? u.fullname : '',
    'Vai trò':u ? VAI_TRO[u.role] : '', 'Thiết bị / Trình duyệt':String(p.device || '').slice(0, 100), 'Trạng thái':ok ? 'Thành công' : 'Sai mật khẩu'}, false, true);
  if (!ok) { cache.put(key, String(fails + 1), 900); throw new Error('LOGIN'); }
  cache.remove(key);
  const token = Utilities.getUuid();
  cache.put('ss_' + token, phien_(u), 21600);
  return Object.assign({token:token}, all_(u));
}

function all_(me) {
  const staff = read_('Staff').map(s => ({id:s.id, fullname:s.fullname, role:s.role, zone:s.zone, username:s.username,
    canTask:canTask_(s), canTruck:canTruck_(s), phone:canTask_(me) || s.id === me.id ? s.phone || '' : ''}));
  const tasks = read_('Tasks').map(t => Object.assign(t, {progress:Number(t.progress) || 0,
    returning:String(t.returning) === 'true', completedAt:t.completedAt || null}));
  const logs = me.role === 'admin'
    ? read_('Logs').slice(-200).reverse().map(l => Object.assign(l, {success:String(l.success) === 'true'})) : [];
  const xem = {};
  tasks.forEach(t => { if (canTask_(me) || canTruck_(me) || t.assigneeId === me.id) xem[t.id] = 1; });
  const history = read_('History').filter(h => xem[h.taskId]).slice(-1500);
  return {user:staff.find(s => s.id === me.id), staff:staff, tasks:tasks, loginLogs:logs, history:history,
    sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/edit' : ''};
}

// ===== Ghi mọi thay đổi trên web sang các tab dễ đọc của Google Sheet =====
const VAI_TRO = {admin:'Admin', deputy:'Phó phòng', warehouse_chief:'Trưởng kho', staff:'Nhân viên'};
const DIEM = {pap:'Port-au-Prince (Tổng kho)', cap:'Cap-Haïtien', gon:'Gonaïves', stm:'Saint-Marc', cay:'Les Cayes', jac:'Jacmel', jer:'Jérémie', hin:'Hinche', pdp:'Port-de-Paix', ftl:'Fort-Liberté'};
function ngay_(d, f) { return d && !isNaN(d) ? Utilities.formatDate(d, 'America/Port-au-Prince', f) : ''; }

// Tìm dòng theo mã ở cột đầu (chưa có thì dùng dòng trống kế tiếp) rồi ghi theo tên cột. Lỗi ở đây không được làm hỏng web.
function ghi_(ten, cotMa, ma, giaTri, chiSua, luonThem) {
  try {
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(ten);
    if (!sh) return;
    const rows = sh.getDataRange().getDisplayValues(), h = rows.findIndex(r => r[0].trim() === cotMa);
    if (h < 0) return;
    let i = luonThem ? -1 : rows.findIndex((r, k) => k > h && r[0].trim() === String(ma));
    const moi = i < 0;
    if (moi && chiSua) return;
    if (moi) { i = rows.findIndex((r, k) => k > h && !r[0].trim()); if (i < 0) i = rows.length; }
    if (i + 1 > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    const dau = rows[h].map(x => x.trim()), viet = Object.assign({}, giaTri);
    viet[cotMa] = String(ma);
    if (!moi) delete viet['Người giao'];
    Object.keys(viet).forEach(k => {
      let c = dau.indexOf(k);
      if (c < 0) {
        if (k !== 'Đổi mật khẩu lúc' && k !== 'Số WhatsApp') return;
        c = dau.push(k) - 1;
        sh.getRange(h + 1, c + 1).setValue(k);
      }
      const o = sh.getRange(i + 1, c + 1), v = String(viet[k] == null ? '' : viet[k]);
      o.clearDataValidations();
      o.setNumberFormat(typeof viet[k] === 'number' ? '0%' : '@').setValue(typeof viet[k] === 'number' ? viet[k] : (/^[=+\-@]/.test(v) ? "'" + v : v));
    });
  } catch (err) { console.error('ghi_ ' + ten + ': ' + err); }
}
// Việc bị xóa: chuyển dòng sang tab "Việc đã xóa" để KPI không tính nữa mà vẫn tra lại được
function catDong_(ten, ma, me) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName(ten);
    const rows = sh ? sh.getDataRange().getDisplayValues() : [], i = rows.findIndex(r => r[0].trim() === String(ma));
    if (i < 0) return;
    let kho = ss.getSheetByName('Việc đã xóa');
    if (!kho) { kho = ss.insertSheet('Việc đã xóa'); kho.appendRow(['Xóa lúc', 'Người xóa', 'Từ tab', 'Nội dung dòng đã xóa']); }
    kho.appendRow([ngay_(new Date(), 'yyyy-MM-dd HH:mm'), me.fullname, ten].concat(rows[i]).map(v => /^[=+\-@]/.test(v) ? "'" + v : v));
    sh.getRange(i + 1, 1, 1, rows[i].length).clearContent();
  } catch (err) { console.error('catDong_ ' + ten + ': ' + err); }
}
function tuan_(han) {   // tuần ISO, bắt đầu thứ Hai như trên web
  const p = String(han || '').slice(0, 10).split('-').map(Number);
  if (p.length < 3 || !p[2]) return '';
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  const nam = d.getUTCFullYear();
  return 'Tuần ' + Math.ceil(((d - Date.UTC(nam, 0, 1)) / 86400000 + 1) / 7) + ' - ' + nam;
}
function ghiViec_(t, me) {
  const xong = t.submittedAt || t.completedAt ? new Date(t.submittedAt || t.completedAt) : null, tao = new Date(Number(String(t.id).replace(/\D/g, '')) || Date.now());
  const p = read_('Staff').find(s => s.id === t.assigneeId), daXong = t.status === 'completed';
  // Hạn chót nhập theo giờ Haiti, dạng yyyy-MM-ddTHH:mm nên dùng thẳng chuỗi, không đổi múi giờ
  const hanChu = String(t.deadline || '').replace('T', ' '), moc = ngay_(xong || new Date(), "yyyy-MM-dd HH:mm");
  ghi_('Lịch sử Công việc', 'Mã việc', t.id, {
    'Tuần': tuan_(t.deadline), 'Ngày giao': ngay_(tao, 'yyyy-MM-dd'), 'Hạn chót': hanChu, 'Ngày hoàn thành': xong ? ngay_(xong, 'yyyy-MM-dd HH:mm') : '',
    'Người giao': me.fullname, 'Người phụ trách': p ? p.fullname : '', 'Hạng mục kho': t.truck ? 'Vận chuyển' : 'Công việc kho', 'Nội dung công việc': t.title,
    'Mức ưu tiên': {high:'Cao', medium:'Trung bình', low:'Thấp'}[t.priority] || '', 'Trạng thái': daXong ? 'Hoàn thành' : t.status === 'review' ? 'Chờ duyệt' : t.status === 'pending' ? 'Chưa làm' : 'Đang làm',
    'Tiến độ (%)': (Number(t.progress) || 0) / 100, 'Đánh giá hạn': moc > hanChu ? 'Quá hạn' : daXong ? 'Đúng hạn' : 'Trong hạn', 'Ghi chú & Đánh giá': t.notes || ''});
  if (t.truck) ghi_('Điều vận Xe', 'Mã chuyến', t.id, {
    'Ngày': ngay_(tao, 'yyyy-MM-dd'), 'Loại chuyến': 'Xuất hàng', 'Biển số xe': t.truck, 'Chi nhánh / NCC': DIEM[t.hubId] || '', 'Trạng thái xe': daXong ? 'Đã về kho' : String(t.returning) === 'true' ? 'Đang quay về' : 'Đang di chuyển',
    'Dự kiến về kho': hanChu, 'Thực tế về kho': xong ? ngay_(xong, 'yyyy-MM-dd HH:mm') : '', 'Người cập nhật & Ghi chú': me.fullname + (t.notes ? ' - ' + t.notes : '')});
}
// Mật khẩu chỉ lưu dạng mã hóa ở APP_Staff; tab dễ đọc chỉ ghi thời điểm đổi và xóa mật khẩu cũ còn sót
function ghiNguoi_(s, doiMatKhau) {
  const co = x => x ? 'Có' : 'Không', g = {'Họ tên / Vị trí':s.fullname, 'Vai trò':VAI_TRO[s.role] || '', 'Quyền giao việc':co(canTask_(chu_(s))), 'Quyền cập nhật xe':co(canTruck_(chu_(s))),
    'Quyền Admin':co(s.role === 'admin'), 'Trạng thái':'Hoạt động', 'Số WhatsApp':s.phone || ''};
  if (doiMatKhau) { g['Mật khẩu'] = ''; g['Đổi mật khẩu lúc'] = ngay_(new Date(), 'yyyy-MM-dd HH:mm'); }
  ghi_('Phân quyền Tài khoản', 'Tên đăng nhập', s.username, g);
}
const chu_ = s => ({role:s.role, canTask:String(s.canTask == null ? '' : s.canTask), canTruck:String(s.canTruck == null ? '' : s.canTruck)});
// Chạy một lần để chép dữ liệu đang có trên web sang các tab dễ đọc
function dongBoSheet() {
  const nguoi = read_('Staff'), admin = nguoi.find(s => s.id === 'st_admin'), viec = read_('Tasks');
  nguoi.forEach(s => ghiNguoi_(s, false));
  viec.forEach(t => ghiViec_(t, admin));
  Logger.log('Đã chép ' + nguoi.length + ' người, ' + viec.length + ' việc');
}

// ===== Lịch sử từng việc: ai làm gì, lúc nào =====
function nhatKy_(taskId, me, kind, text) {
  upsert_('History', {id:'h_' + Utilities.getUuid(), taskId:taskId, at:new Date().toISOString(), by:me.fullname, kind:kind, text:text || ''});
}
function lichSu_(cu, moi, me) {
  if (!cu) return nhatKy_(moi.id, me, 'create', '');
  const chuoi = v => String(v == null ? '' : v);
  if (cu.status !== moi.status) nhatKy_(moi.id, me, moi.status === 'review' ? 'submit' : moi.status === 'completed' ? 'approve' : 'status', moi.status);
  else if (chuoi(Number(cu.progress) || 0) !== chuoi(Number(moi.progress) || 0)) nhatKy_(moi.id, me, 'progress', (Number(cu.progress) || 0) + '% > ' + (Number(moi.progress) || 0) + '%');
  const doi = ['title','assigneeId','deadline','priority','hubId','truck','notes'].filter(k => chuoi(cu[k]) !== chuoi(moi[k]));
  if (doi.length) nhatKy_(moi.id, me, 'edit', doi.join(','));
  if (moi.notifiedAt && chuoi(cu.notifiedAt) !== chuoi(moi.notifiedAt)) nhatKy_(moi.id, me, 'notify', '');
}

// Chạy một lần: cất các dòng dữ liệu mẫu (CV-..., XE-...) sang tab riêng để KPI chỉ tính việc thật
function catDuLieuMau() {
  const ss = SpreadsheetApp.openById(SHEET_ID), kho = ss.getSheetByName('Dữ liệu mẫu (đã cất)') || ss.insertSheet('Dữ liệu mẫu (đã cất)');
  let n = 0;
  [['Lịch sử Công việc', /^CV-00[1-5]$/], ['Điều vận Xe', /^XE-00[1-3]$/]].forEach(x => {
    const sh = ss.getSheetByName(x[0]);
    if (!sh) return;
    sh.getDataRange().getDisplayValues().forEach((r, i) => {
      if (!x[1].test(r[0].trim())) return;
      kho.appendRow([x[0]].concat(r));
      sh.getRange(i + 1, 1, 1, r.length).clearContent();
      n++;
    });
  });
  Logger.log('Đã cất ' + n + ' dòng mẫu');
}

function hash_(pw, salt) {
  let h = salt + pw;
  for (let i = 0; i < 500; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return h;
}
function withPassword_(rec, pw) { rec.salt = Utilities.getUuid(); rec.hash = hash_(pw, rec.salt); return rec; }

function sheet_(name) {
  const ss = SpreadsheetApp.openById(SHEET_ID), tab = 'APP_' + name;
  let sh = ss.getSheetByName(tab);
  if (!sh) {
    sh = ss.insertSheet(tab);
    sh.getRange(1, 1, sh.getMaxRows(), COLS[name].length).setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  const n = COLS[name].length, dau = sh.getRange(1, 1, 1, n).getDisplayValues()[0];
  if (dau.join() !== COLS[name].join()) {
    if (dau[0] && dau[0] !== 'id') sh.insertRowBefore(1);   // dòng 1 đang là dữ liệu: giữ lại, chèn tiêu đề lên trên
    sh.getRange(1, 1, 1, n).setNumberFormat('@').setValues([COLS[name]]);
  }
  return sh;
}
function read_(name) {
  return sheet_(name).getDataRange().getDisplayValues().slice(1).filter(r => r[0])
    .map(r => COLS[name].reduce((o, k, i) => (o[k] = r[i], o), {}));
}
function upsert_(name, obj) {
  if (!obj || !obj.id) throw new Error('Thiếu id');
  const sh = sheet_(name), ids = sh.getDataRange().getDisplayValues().map(r => r[0]);
  let row = ids.indexOf(String(obj.id)) + 1;
  if (!row) {
    row = sh.getLastRow() + 1;
    if (row > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
  }
  const values = COLS[name].map(k => {
    const v = obj[k] == null ? '' : String(obj[k]);
    return /^[=+\-@]/.test(v) ? "'" + v : v;   // chặn chèn công thức
  });
  sh.getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values]);
}
function remove_(name, id) {
  const sh = sheet_(name), row = sh.getDataRange().getDisplayValues().map(r => r[0]).indexOf(String(id)) + 1;
  if (row > 1) sh.deleteRow(row);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
