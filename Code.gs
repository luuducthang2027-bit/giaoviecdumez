const SHEET_ID = '1dm9onUOfoSFuRyjTjnpw2VEPjTStcN_4Qqnvz4Su_do';
const COLS = {
  Tasks: ['id','title','assigneeId','priority','hubId','truck','deadline','progress','status','returning','notes','completedAt','updatedAt','notifiedAt','submittedAt','approvedBy','createdBy','kind'],
  Staff: ['id','fullname','role','zone','username','salt','hash','canTask','canTruck','phone','code','title'],
  Logs: ['id','timestamp','username','role','device','success'],
  History: ['id','taskId','at','by','kind','text'],
  Trips: ['id','date','route','status','place','note','updatedAt','by','plate','driver','phone','departedAt'],
  Forms: ['id','no','date','from','to','status','data','updatedAt','by']
};
// Ai cũng tạo việc giao cho người khác được. canTask: duyệt, sửa, xóa mọi việc (mặc định phó phòng, trưởng kho)
const canTask_ = s => s.role === 'admin' || (s.canTask ? s.canTask === 'true' : ['deputy','warehouse_chief'].indexOf(s.role) >= 0);
// Cấp bậc: admin > trưởng kho > phó phòng > nhân viên. Cấp dưới không duyệt, sửa, xóa việc của cấp trên, trừ việc chính mình giao.
const CAP = {admin:4, warehouse_chief:3, deputy:2, staff:1};
function coTren_(me, t, nguoi) {
  if (!canTask_(me)) return false;
  if (me.role === 'admin' || t.createdBy === me.id) return true;
  const cap = id => { const p = nguoi.find(s => s.id === id); return p ? CAP[p.role] || 1 : 0; }, giao = cap(t.createdBy);
  return cap(t.assigneeId) <= CAP[me.role] && (giao === CAP.admin || giao <= CAP[me.role]);
}
// Định vị xe: admin cấp riêng từng người, sửa được vị trí, trạng thái, biển số, tài xế. Trình ký, chờ duyệt, nhắn tin, quản trị: chỉ admin.
const canTruck_ = s => s.role === 'admin' || s.canTruck === 'true';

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
    case 'logout': CacheService.getScriptCache().remove('ss_' + p.token); return {};
    case 'upsertTask': {
      const old = read_('Tasks').find(t => t.id === d.id), cuaToi = !!old && old.assigneeId === me.id, tren = old ? coTren_(me, old, read_('Staff')) : canTask;
      const quan = !old || tren || old.createdBy === me.id;   // người giao việc sửa được việc mình giao
      need(quan || cuaToi);
      if (old && !tren && cuaToi && old.status === 'completed') throw new Error('Việc đã được duyệt hoàn thành, không sửa được');
      let moi = Object.assign({}, d);
      if (!quan) {
        moi = Object.assign({}, old);
        ['progress','status','returning','updatedAt'].forEach(k => moi[k] = d[k]);
      }
      if (!String(moi.title || '').trim()) throw new Error('Chưa nhập nội dung');
      // Mã do trình duyệt gửi lên phải đúng dạng, chặn chèn mã độc vào màn hình người khác
      if (!/^[\w-]{1,60}$/.test(moi.id) || ['pending','in_progress','returning','review','completed'].indexOf(moi.status) < 0 || (moi.hubId && !DIEM[moi.hubId]) || (moi.kind && !LOAI_VIEC[moi.kind]) || !/^\d{4}-\d\d-\d\dT\d\d:\d\d/.test(moi.deadline || '')) throw new Error('Yêu cầu không hợp lệ');
      ['title','truck','notes'].forEach(k => moi[k] = String(moi[k] == null ? '' : moi[k]).slice(0, k === 'notes' ? 2000 : 300));
      if (!read_('Staff').some(s => s.id === moi.assigneeId)) throw new Error('Chưa chọn người phụ trách');
      moi.createdBy = old ? old.createdBy : me.id;
      // Không ai tự duyệt việc của mình, trừ người có quyền duyệt
      if (!tren && (Number(moi.progress) >= 100 || moi.status === 'completed' || moi.status === 'review')) {
        if (!old) Object.assign(moi, {status:'pending', progress:0, returning:false, completedAt:''});
        else if (!quan || cuaToi || moi.assigneeId === me.id) Object.assign(moi, {status:'review', progress:100, returning:false, completedAt:''});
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
      const t = read_('Tasks').find(x => x.id === d.id), lyDo = String(d.note || '').trim().slice(0, 500), gio = new Date().toISOString();
      need(t && (coTren_(me, t, read_('Staff')) || (t.createdBy === me.id && t.assigneeId !== me.id)));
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
      need(t && (canTask || t.createdBy === me.id || t.assigneeId === me.id));
      if (!chu) throw new Error('Chưa nhập nội dung');
      nhatKy_(t.id, me, 'comment', chu);
      return {};
    }
    case 'deleteTask': {
      const t = read_('Tasks').find(x => x.id === d.id);
      if (!t) return {};
      need(coTren_(me, t, read_('Staff')) || (t.createdBy === me.id && t.status !== 'completed'));
      remove_('Tasks', d.id);
      remove_('Trips', d.id);
      ['Lịch sử Công việc', 'Điều vận Xe'].forEach(x => catDong_(x, d.id, me));
      return {};
    }
    case 'trips': {
      need(canTruck);
      let tuSheet = [], loi = '';
      try { tuSheet = chuyen_(); } catch (err) { loi = String(err.message || err); console.error('chuyen_: ' + loi); }
      return {trips:chuyenViec_().concat(tuSheet).sort((a, b) => a.date < b.date ? 1 : a.date > b.date ? -1 : 0), sheetError:loi, from:XE_TU_NGAY, url:!isAdmin ? '' : 'https://docs.google.com/spreadsheets/d/' + xeSheet_() + '/edit#gid=' + XE_GID};
    }
    case 'drivers': need(canTruck); return {drivers:taiXe_()};
    case 'saveTrip': {
      need(canTruck);
      const viec = read_('Tasks').find(t => t.id === d.id), c = viec ? xeCuaViec_(viec, read_('Trips').find(x => x.id === d.id)) : chuyen_().find(x => x.id === d.id);
      if (!c || !XE_TRANG_THAI[d.status]) throw new Error('Không tìm thấy chuyến xe, bấm tải lại');
      if (!isAdmin) d.departedAt = d.status === 'wait' ? '' : c.departedAt || d.departedAt;   // giờ khởi hành quyết định hạn 4 ngày, chỉ admin sửa
      const v = {id:c.id, date:c.date, route:c.from + ' - ' + c.to, status:d.status, place:String(d.place || '').trim().slice(0, 100), note:'', plate:String(d.plate || '').trim().toUpperCase().slice(0, 20), driver:String(d.driver || '').trim().slice(0, 80), phone:String(d.phone || '').replace(/\D/g, '').slice(0, 15),
        departedAt:/^\d{4}-\d\d-\d\dT\d\d:\d\d$/.test(d.departedAt) ? d.departedAt : '', updatedAt:new Date().toISOString(), by:me.fullname};
      upsert_('Trips', v);
      ghi_('Điều vận Xe', 'Mã chuyến', c.id, {'Ngày':c.date, 'Loại chuyến':c.type, 'Chi nhánh / NCC':c.to, 'Trạng thái xe':XE_TRANG_THAI[d.status],
        'Biển số xe':v.plate, 'Dự kiến về kho':d.dueText ? String(d.dueText).slice(0, 20) : '',
        'Thực tế về kho':d.status === 'back' ? ngay_(new Date(), 'yyyy-MM-dd HH:mm') : '', 'Người cập nhật & Ghi chú':[me.fullname, c.partner, v.driver && 'tài xế ' + v.driver, v.phone, v.place && 'vị trí ' + v.place].filter(Boolean).join(' - ')});
      if (viec) {   // xe của một việc: ghi biển số vào việc và để lại lịch sử
        viec.truck = v.plate; viec.updatedAt = v.updatedAt;
        upsert_('Tasks', viec);
        nhatKy_(viec.id, me, 'truck', [v.status, v.plate, v.driver, v.place].map(x => String(x).replace(/\|/g, ' ')).join('|'));
      }
      return {trip:v};
    }
    case 'forms': need(isAdmin); return {forms:read_('Forms')};
    case 'saveForm': {
      need(isAdmin && /^ph_\d+$/.test(d.id || ''));
      const f = {id:d.id, no:String(d.no || '').slice(0, 60), date:d.date, from:d.from, to:d.to, status:['draft','sent','signed'].indexOf(d.status) < 0 ? 'draft' : d.status, data:String(d.data || ''), updatedAt:new Date().toISOString(), by:me.fullname};
      if (f.data.length > 45000) throw new Error('Phiếu quá dài, hãy bớt việc hoặc tách phiếu');
      const n = JSON.parse(f.data);
      upsert_('Forms', f);
      const ss = SpreadsheetApp.openById(SHEET_ID);
      if (!ss.getSheetByName('Trình ký')) ss.insertSheet('Trình ký').appendRow(['Mã phiếu', 'Số văn bản', 'Ngày lập', 'Từ ngày', 'Đến ngày', 'Người nhận', 'Nhiệm vụ', 'Trạng thái', 'Cập nhật lúc', 'Người lập']);
      ghi_('Trình ký', 'Mã phiếu', f.id, {'Số văn bản':f.no, 'Ngày lập':f.date, 'Từ ngày':f.from, 'Đến ngày':f.to, 'Người nhận':(n.nguoi || []).map(x => x.name).join(', '),
        'Nhiệm vụ':(n.viec || []).map((x, i) => (i + 1) + '. ' + x.t.vi).join('\n'), 'Trạng thái':{draft:'Nháp', sent:'Đã trình', signed:'Đã ký'}[f.status], 'Cập nhật lúc':ngay_(new Date(), 'yyyy-MM-dd HH:mm'), 'Người lập':me.fullname});
      return {form:f};
    }
    case 'deleteForm': need(isAdmin); remove_('Forms', d.id); ghi_('Trình ký', 'Mã phiếu', d.id, {'Trạng thái':'Đã xóa'}, true); return {};
    case 'translate': {
      need(isAdmin && ['vi','en','ht'].indexOf(d.from) >= 0 && ['vi','en','ht'].indexOf(d.to) >= 0);
      return {texts:(d.texts || []).slice(0, 80).map(x => String(x || '').trim() ? LanguageApp.translate(String(x).slice(0, 1000), d.from, d.to) : '')};
    }
    case 'upsertStaff': {
      need(isAdmin && /^[\w-]{1,60}$/.test(d.id || '') && VAI_TRO[d.role]);
      const list = read_('Staff'), old = list.find(s => s.id === d.id);
      const name = String(d.username || '').trim().toLowerCase();
      need(name);
      if (list.some(s => s.id !== d.id && s.username.toLowerCase() === name)) throw new Error('Tên đăng nhập đã tồn tại');
      const rec = {id:d.id, fullname:d.fullname, role:d.role, zone:d.zone, username:name,
        salt: old ? old.salt : '', hash: old ? old.hash : '',
        canTask: d.canTask === true, canTruck: d.role === 'admin' || d.canTruck === true, code: String(d.code || '').trim().slice(0, 20), title: String(d.title || '').trim().slice(0, 80), phone: String(d.phone || '').replace(/\D/g, '')};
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
  const tong = Number(cache.get('fail_all') || 0);   // bị dò mật khẩu liên tục thì ngừng ghi nhật ký để khỏi đầy trang tính
  const ok = !!u && hash_(String(p.password || ''), u.salt) === u.hash;
  if (ok || tong < 60) upsert_('Logs', {id:'log_' + Utilities.getUuid(), timestamp:new Date().toISOString(), username:name,
    role: ok ? u.role : '-', device:String(p.device || '').slice(0, 100), success:ok});
  if (ok || tong < 60) ghi_('Nhật ký Đăng nhập', 'Thời gian đăng nhập', ngay_(new Date(), 'yyyy-MM-dd HH:mm:ss'), {'Tên đăng nhập':name, 'Họ tên / Vị trí':u ? u.fullname : '',
    'Vai trò':u ? VAI_TRO[u.role] : '', 'Thiết bị / Trình duyệt':String(p.device || '').slice(0, 100), 'Trạng thái':ok ? 'Thành công' : 'Sai mật khẩu'}, false, true);
  if (!ok) { cache.put('fail_all', String(tong + 1), 900); cache.put(key, String(fails + 1), 900); throw new Error('LOGIN'); }
  cache.remove(key);
  const token = Utilities.getUuid();
  cache.put('ss_' + token, phien_(u), 21600);
  return Object.assign({token:token}, all_(u));
}

function all_(me) {
  const staff = read_('Staff').map(s => ({id:s.id, fullname:s.fullname, role:s.role, zone:s.zone, username:me.role === 'admin' || s.id === me.id ? s.username : '',
    canTask:canTask_(s), canTruck:canTruck_(s), code:me.role === 'admin' ? s.code : '', title:me.role === 'admin' ? s.title : '', phone:canTask_(me) || s.id === me.id ? s.phone || '' : ''}));
  const tasks = read_('Tasks').map(t => Object.assign(t, {progress:Number(t.progress) || 0,
    returning:String(t.returning) === 'true', completedAt:t.completedAt || null}));
  // Thông tin xe đi kèm việc; số điện thoại tài xế chỉ cho người liên quan
  const xe = {};
  read_('Trips').forEach(x => xe[x.id] = x);
  tasks.forEach(t => { const x = xe[t.id]; if (x) t.xe = {status:x.status, place:x.place, driver:x.driver, departedAt:x.departedAt, by:x.by, updatedAt:x.updatedAt,
    phone:canTask_(me) || canTruck_(me) || t.createdBy === me.id || t.assigneeId === me.id ? x.phone : ''}; });
  const logs = me.role === 'admin'
    ? read_('Logs').slice(-200).reverse().map(l => Object.assign(l, {success:String(l.success) === 'true'})) : [];
  const xem = {};
  tasks.forEach(t => { if (canTask_(me) || t.createdBy === me.id || t.assigneeId === me.id) xem[t.id] = 1; });
  const history = read_('History').filter(h => xem[h.taskId]).slice(-1500);
  return {user:staff.find(s => s.id === me.id), staff:staff, tasks:tasks, loginLogs:logs, history:history,
    sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/edit' : ''};
}

// ===== Ghi mọi thay đổi trên web sang các tab dễ đọc của Google Sheet =====
const VAI_TRO = {admin:'Admin', deputy:'Phó phòng', warehouse_chief:'Trưởng kho', staff:'Nhân viên'};
// 8 chi nhánh: NOR, NOT, ART, CEN, SUD, OUE01, OUE02, OUE03. Bốn điểm cuối chỉ giữ cho việc cũ.
const DIEM = {pap:'Port-au-Prince (Tổng kho)', cap:'NOR, Cap-Haïtien', pdp:'NOT, Port-de-Paix', gon:'ART, Gonaïves', hin:'CEN, Hinche', cay:'SUD, Les Cayes', oue1:'OUE01, Pétion-Ville', oue2:'OUE02, Léogâne', oue3:'OUE03, Bon Repos', stm:'Saint-Marc', jac:'Jacmel', jer:'Jérémie', ftl:'Fort-Liberté'};
const LOAI_VIEC = {truck:'Điều hành đặt xe', prep:'Soạn hàng hóa'};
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
    'Người giao': me.fullname, 'Người phụ trách': p ? p.fullname : '', 'Hạng mục kho': LOAI_VIEC[t.kind] ? LOAI_VIEC[t.kind] + (t.hubId && t.hubId !== 'pap' ? ' - ' + DIEM[t.hubId] : '') : t.truck ? 'Vận chuyển' : 'Công việc kho', 'Nội dung công việc': t.title,
    'Mức ưu tiên': {high:'Cao', medium:'Trung bình', low:'Thấp'}[t.priority] || '', 'Trạng thái': daXong ? 'Hoàn thành' : t.status === 'review' ? 'Chờ duyệt' : t.status === 'pending' ? 'Chưa làm' : 'Đang làm',
    'Tiến độ (%)': (Number(t.progress) || 0) / 100, 'Đánh giá hạn': moc > hanChu ? 'Quá hạn' : daXong ? 'Đúng hạn' : 'Trong hạn', 'Ghi chú & Đánh giá': t.notes || ''});
  if (t.truck && !read_('Trips').some(x => x.id === t.id)) ghi_('Điều vận Xe', 'Mã chuyến', t.id, {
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

// ===== Chuyến xe: đọc tab "2026 DETAIL" của file CONTROL TRANSPORT, không ghi gì vào file đó =====
// Mã file xe nằm ở Cài đặt dự án > Thuộc tính tập lệnh, tên XE_SHEET. Không ghi vào mã nguồn vì repo công khai.
const xeSheet_ = () => PropertiesService.getScriptProperties().getProperty('XE_SHEET') || '';
const XE_GID = 257444868, XE_TU_NGAY = '2026-12-27';   // chuyến trước ngày này không lấy
const XE_TRANG_THAI = {wait:'Chưa khởi hành', depart:'Đã khởi hành', moving:'Đang đi', arrived:'Đã đến điểm đến', unload:'Đang dỡ hàng', return:'Đang quay trở về', back:'Đã về kho'};
// Việc loại "Điều hành đặt xe" hoặc việc đã có biển số cũng là một chuyến xe
function xeCuaViec_(t, v) {
  v = v || {};
  return {id:t.id, src:'task', date:String(t.deadline).slice(0, 10), type:'Giao việc', from:'Dumez', to:DIEM[t.hubId] || 'Dumez', goods:t.title + (t.notes ? '. ' + t.notes : ''), plan:'', partner:'', status:v.status || 'wait', place:v.place || '',
    updatedAt:v.updatedAt || '', by:v.by || '', plate:t.truck || '', driver:v.driver || '', phone:v.phone || '', departedAt:v.departedAt || ''};
}
function chuyenViec_() {
  const da = {};
  read_('Trips').forEach(x => da[x.id] = x);
  return read_('Tasks').filter(t => da[t.id] || ((t.kind === 'truck' || t.truck) && t.status !== 'completed' && String(t.deadline).slice(0, 10) >= XE_TU_NGAY)).map(t => xeCuaViec_(t, da[t.id]));
}
function chuyen_() {
  const ss = SpreadsheetApp.openById(xeSheet_()), sh = ss.getSheets().filter(x => x.getSheetId() === XE_GID)[0];
  if (!sh || sh.getLastRow() < 5) return [];
  const da = {}, dem = {}, chu = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  read_('Trips').forEach(x => da[x.id] = x);
  const kq = [];
  sh.getRange(5, 3, sh.getLastRow() - 4, 20).getDisplayValues().forEach(r => {   // cột C đến V, ngày hiện dạng tháng/ngày/năm
    const m = r[0].trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    const ngay = m ? m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) : '';
    if (!ngay || ngay < XE_TU_NGAY || !chu(r[2]) || !chu(r[3])) return;
    const x = {date:ngay, type:chu(r[1]), from:chu(r[2]), to:chu(r[3]), goods:chu(r[16]), plan:chu(r[17]), partner:chu(r[18])};
    // Mã chuyến theo ngày, loại xe, tuyến và thứ tự trong ngày: sửa mô tả hay đơn vị vận chuyển không làm mất trạng thái
    const khoa = [x.date, x.type, x.from, x.to].join('|');
    dem[khoa] = (dem[khoa] || 0) + 1;
    x.id = 'CX-' + ngay.slice(2).replace(/-/g, '') + '-' + Array.from(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, khoa + '|' + dem[khoa], Utilities.Charset.UTF_8)).slice(0, 3).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').toUpperCase();
    const v = da[x.id] || {};
    kq.push(Object.assign(x, {status:v.status || 'wait', place:v.place || '', updatedAt:v.updatedAt || '', by:v.by || '', plate:v.plate || '', driver:v.driver || '', phone:v.phone || '', departedAt:v.departedAt || ''}));
  });
  return kq.sort((a, b) => a.date < b.date ? 1 : a.date > b.date ? -1 : 0);
}

// Gợi ý xe, tài xế: tab VanChuyen của file biên bản bàn giao (mã file ở thuộc tính HANDOVER_SHEET), thêm người chỉ có trong BienBan.
// Chỉ đọc. Không lấy số giấy tờ tùy thân.
function taiXe_() {
  const cache = CacheService.getScriptCache(), san = cache.get('tai_xe_2');
  if (san) return JSON.parse(san);
  const ma = PropertiesService.getScriptProperties().getProperty('HANDOVER_SHEET');
  if (!ma) return [];
  const ss = SpreadsheetApp.openById(ma), kq = [], da = {};
  const them = (ten, xe, viTri, sdt, chat) => {
    const m = String(xe).toUpperCase().match(/[A-Z]{1,3}[- ]?\d{2,6}/), plate = m && m[0] !== 'ABC-123' ? m[0].replace(' ', '-') : '';
    const name = String(ten).replace(/\s+/g, ' ').trim(), khoa = name.toLowerCase() + '|' + plate;
    if (!name || da[khoa] || /^[A-Z]{1,3}[- ]?\d{2,6}$/i.test(name) || (chat && !(plate && /driver/i.test(viTri)))) return;   // biên bản ghi lệch cột thì bỏ
    da[khoa] = 1;
    kq.push({name:name, plate:plate, phone:String(sdt).split('/')[0].replace(/\D/g, ''), by:/partner/i.test(viTri) ? String(viTri).replace(/^.*partner/i, '').trim() : ''});
  };
  const vc = ss.getSheetByName('VanChuyen'), bb = ss.getSheetByName('BienBan');
  if (vc && vc.getLastRow() > 1) vc.getRange(2, 1, vc.getLastRow() - 1, 5).getDisplayValues().forEach(r => them(r[0], r[1], r[2], r[4]));
  if (bb && bb.getLastRow() > 1) {
    const dau = bb.getRange(1, 1, 1, bb.getLastColumn()).getDisplayValues()[0].map(x => x.trim()), c = dau.indexOf('Shipping name') + 1;
    if (c) bb.getRange(2, c, bb.getLastRow() - 1, 5).getDisplayValues().reverse().forEach(r => them(r[0], r[1], r[2], r[4], true));
  }
  try { cache.put('tai_xe_2', JSON.stringify(kq), 600); } catch (err) { console.error('tai_xe: ' + err); }
  return kq;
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
  const doi = ['title','kind','assigneeId','deadline','priority','hubId','truck','notes'].filter(k => chuoi(cu[k]) !== chuoi(moi[k]));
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
