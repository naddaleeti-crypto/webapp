const S = {
  Users: ['id','username','password','name','role'],
  People: ['id','name','lab'],
  Labs: ['id','name'],
  Rooms: ['id','name','floor','capacity','layouts','images'],
  Equipment: ['id','name'],
  Bookings: ['id','created','person','lab','phone','title','room','layout','startDate','startTime','endDate','endTime','equipment','attendees','status','approver','approvedAt','cancelReason']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ระบบจองห้องประชุม ศวก.4 สระบุรี')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* รันฟังก์ชันนี้ครั้งแรกจากหน้า Apps Script */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(S).forEach(n => {
    if (!ss.getSheetByName(n)) {
      const sh = ss.insertSheet(n);
      ss.getSheetByName(n).setFrozenRows(1);
    }
    ss.getSheetByName(n).getRange(1, 1, 1, S[n].length).setValues([S[n]]);
  });
  if (!rows_('Labs').length) ['ฝ่ายบริหารทั่วไป','กลุ่มพัฒนาคุณภาพและวิชาการ','ห้องปฏิบัติการจุลชีววิทยา','ห้องปฏิบัติการเคมี','ห้องปฏิบัติการยา','ห้องปฏิบัติการรังสีและเครื่องมือแพทย์','ห้องปฏิบัติการพยาธิวิทยาคลินิก','ห้องปฏิบัติการพิษวิทยา']
    .forEach(name => save_('Labs', {name}));
  if (!rows_('People').length) save_('People', {name:'ผู้ใช้ตัวอย่าง', lab:'ฝ่ายบริหารทั่วไป'});
  if (!rows_('Rooms').length) {
    save_('Rooms', {name:'ห้องประชุมชั้น 2 (ตัวอย่าง)', floor:'2', capacity:'20'});
    save_('Rooms', {name:'ห้องประชุมชั้น 3 (ตัวอย่าง)', floor:'3', capacity:'80', layouts:'แบบตัว U,แบบห้องเรียน,แบบเธียเตอร์,แบบกลุ่ม'});
  }
  if (!rows_('Equipment').length) ['โปรเจกเตอร์','ไมโครโฟน','คอมพิวเตอร์โน้ตบุ๊ก','ชุดประชุมออนไลน์'].forEach(name => save_('Equipment', {name}));
  if (!rows_('Users').length) {
    const pw = Utilities.getUuid().slice(0, 10);
    save_('Users', {username:'admin', password:pw, name:'ผู้ดูแลระบบ', role:'admin'});
    Logger.log('username: admin  password: ' + pw);
  }
}

function sheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows_(n) {
  return sheet_(n).getDataRange().getDisplayValues().slice(1)
    .map(r => Object.fromEntries(S[n].map((k, i) => [k, r[i]])));
}
function save_(n, o) {
  if (!o.id) o.id = Utilities.getUuid();
  const i = rows_(n).findIndex(r => r.id === o.id);
  // ใส่ ' นำหน้าเพื่อเก็บเป็นข้อความ และกันการแทรกสูตร
  const v = [S[n].map(k => "'" + (o[k] == null ? '' : o[k]))];
  const sh = sheet_(n);
  if (i < 0) sh.appendRow(v[0]);
  else sh.getRange(i + 2, 1, 1, S[n].length).setValues(v);
  return o;
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'); }

function user_(token) {
  const id = token && CacheService.getScriptCache().get(token);
  return id ? rows_('Users').find(u => u.id === id) : null;
}
function need_(token, roles) {
  const u = user_(token);
  if (!u || !roles.includes(u.role)) throw new Error('ไม่มีสิทธิ์ หรือหมดเวลาเข้าระบบ กรุณา Login ใหม่');
  return u;
}
function login(username, password) {
  const u = rows_('Users').find(x => password && x.username === username && x.password === String(password));
  if (!u) throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(token, u.id, 21600);
  return token;
}
function locked_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
}

function getData(token) {
  const u = user_(token), now = now_();
  const bookings = rows_('Bookings').map(b => {
    if (b.status === 'approved' && b.endDate + ' ' + b.endTime < now) b.status = 'done';
    if (!u) delete b.phone;
    return b;
  });
  return { me: u ? {name:u.name, role:u.role} : null, bookings,
    people: rows_('People'), labs: rows_('Labs'), rooms: rows_('Rooms'), equipment: rows_('Equipment') };
}

/* จองหลายวัน = ใช้ช่วงเวลาเดียวกันของแต่ละวัน */
function check_(b) {
  const date = /^\d{4}-\d\d-\d\d$/, time = /^\d\d:\d\d$/;
  if (!date.test(b.startDate) || !date.test(b.endDate) || !time.test(b.startTime) || !time.test(b.endTime) ||
      b.endDate < b.startDate || b.endTime <= b.startTime) throw new Error('วันหรือเวลาไม่ถูกต้อง');
  const hit = rows_('Bookings').find(x => x.id !== b.id && x.room === b.room && x.status !== 'cancelled' &&
    x.startDate <= b.endDate && x.endDate >= b.startDate && x.startTime < b.endTime && x.endTime > b.startTime);
  if (hit) throw new Error('ห้องนี้มีการจองซ้อนเวลา: ' + hit.title);
}

function createBooking(f) {
  return locked_(() => {
    if (!rows_('People').some(p => p.name === f.person)) throw new Error('กรุณาเลือกชื่อผู้จองจากรายการ');
    if (!rows_('Labs').some(l => l.name === f.lab)) throw new Error('กรุณาเลือกห้องปฏิบัติการจากรายการ');
    const room = rows_('Rooms').find(r => r.name === f.room);
    if (!room) throw new Error('กรุณาเลือกห้องประชุมจากรายการ');
    if (room.layouts && !f.layout) throw new Error('กรุณาเลือกรูปแบบการจัดห้อง');
    if (!String(f.title || '').trim()) throw new Error('กรุณาระบุหัวข้อการประชุม');
    const b = Object.assign({}, f, {id:'', created:now_(), status:'pending', approver:'', approvedAt:'', cancelReason:''});
    check_(b);
    save_('Bookings', b);
  });
}

function setStatus(token, id, status, reason) {
  const u = need_(token, ['admin','approver']);
  if (!['approved','cancelled'].includes(status)) throw new Error('สถานะไม่ถูกต้อง');
  reason = status === 'cancelled' ? String(reason || '').trim() : '';
  if (status === 'cancelled' && !reason) throw new Error('กรุณาระบุเหตุผลที่ยกเลิก');
  locked_(() => {
    const b = rows_('Bookings').find(x => x.id === id);
    if (!b) throw new Error('ไม่พบรายการ');
    if (status === 'approved') check_(b);
    save_('Bookings', Object.assign(b, {status, approver:u.name, approvedAt:now_(), cancelReason:reason}));
  });
}

function adminList(token, n) {
  need_(token, ['admin']);
  if (!S[n]) throw new Error('ไม่พบตาราง');
  return { cols: S[n], rows: rows_(n) };
}

function adminSave(token, n, o) {
  const me = need_(token, ['admin']);
  if (!S[n]) throw new Error('ไม่พบตาราง');
  locked_(() => {
    const old = rows_(n).find(r => r.id === o.id);
    if (n === 'Users') {
      if (!o.username || rows_(n).some(r => r.username === o.username && r.id !== o.id)) throw new Error('ชื่อผู้ใช้ว่างหรือซ้ำ');
      if (o.id === me.id && o.role !== 'admin') throw new Error('ลดสิทธิ์ตัวเองไม่ได้');
      if (!o.password && !old) throw new Error('กรุณาตั้งรหัสผ่าน');
      o.password = o.password || old.password;
    }
    if (n === 'Bookings' && o.status !== 'cancelled') check_(o);
    if (n === 'Bookings' && o.status === 'cancelled' && !String(o.cancelReason || '').trim()) throw new Error('กรุณาระบุเหตุผลที่ยกเลิก');
    save_(n, o);
    // เปลี่ยนชื่อห้องแล้วปรับรายการจองเดิมตาม
    if (n === 'Rooms' && old && old.name !== o.name)
      rows_('Bookings').filter(b => b.room === old.name).forEach(b => save_('Bookings', Object.assign(b, {room:o.name})));
  });
}

function adminDelete(token, n, id) {
  const me = need_(token, ['admin']);
  if (!S[n] || (n === 'Users' && id === me.id)) throw new Error('ลบรายการนี้ไม่ได้');
  locked_(() => {
    const i = rows_(n).findIndex(r => r.id === id);
    if (i >= 0) sheet_(n).deleteRow(i + 2);
  });
}

function uploadImage(token, dataUrl, name) {
  need_(token, ['admin']);
  const m = String(dataUrl).match(/^data:(image\/[\w.+-]+);base64,(.+)$/);
  if (!m) throw new Error('รองรับเฉพาะไฟล์รูปภาพ');
  const it = DriveApp.getFoldersByName('MeetingRoomImages');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('MeetingRoomImages');
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}
