/* ระบบสมัครนักศึกษา + บันทึกข้อมูลนักศึกษา — มหาวิทยาลัยสี่ทิศบูรพา
 * วิธีติดตั้ง: สร้าง Google ชีทใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้
 * รันฟังก์ชัน setup() หนึ่งครั้ง (อนุญาตสิทธิ์) > ทำให้ใช้งานได้ > เว็บแอป
 * เรียกใช้ในฐานะ: ฉัน / ผู้มีสิทธิ์เข้าถึง: ทุกคน > คัดลอก URL ไปใส่ API_URL ใน index.html */

const KEYS = ['prefix','firstTh','lastTh','firstEn','lastEn','gender','dob','age','height','weight','marital','nation','religion','blood','school','schoolProv','track','gpax','addr','sub','dist','prov','zip','gName','gRel'];
const HEAD = ['อีเมล','รหัสผ่าน(แฮช)','salt','token','สมัครเมื่อ','รูปถ่าย', ...KEYS];
const NC = HEAD.length;                       // คอลัมน์ checkbox 3 ช่องต่อจากนี้
const CHK = ['กำลังตรวจสอบ','ตรวจสอบแล้ว','ยืนยันสถานะนักศึกษา'];
const T_USER = 'นักศึกษา', T_APP = 'ใบสมัคร', T_GAL = 'แกลเลอรี';

function setup() {
  const ss = SpreadsheetApp.getActive();
  const mk = (n, h) => { const s = ss.getSheetByName(n) || ss.insertSheet(n); if (!s.getLastRow()) s.appendRow(h); s.setFrozenRows(1); s.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#f9e9ef'); return s; };
  mk(T_USER, [...HEAD, ...CHK]); mk(T_APP, ['เลขที่ใบสมัคร','อีเมล','รอบ','ตัวเลือก','ส่งเมื่อ']); mk(T_GAL, ['id','อีเมล','ชื่อผลงาน','url','เพิ่มเมื่อ']);
  const u = ss.getSheetByName(T_USER);
  u.getRange(2, 7, 999, KEYS.length).setNumberFormat('@');   // เก็บเป็นข้อความ กัน 0 นำหน้าหาย
  u.hideColumns(2, 3);                                // ซ่อนแฮช/salt/token
  if (!PropertiesService.getScriptProperties().getProperty('FOLDER'))
    PropertiesService.getScriptProperties().setProperty('FOLDER', DriveApp.createFolder('SBU-uploads').getId());
}

/* รันครั้งเดียวถ้าชีทเดิมมีข้อมูลหลุดไปอยู่แถว 1001 ขึ้นไป: ดึงข้อมูลขึ้นมาเรียงติดกันใต้หัวตาราง */
function repair() {
  const s = sh(T_USER), w = NC + 3, v = s.getDataRange().getValues();
  const rows = v.slice(1).filter(r => r[0] !== '').map(r => r.slice(0, NC).concat([r[NC] === true, r[NC + 1] === true, r[NC + 2] === true]));
  const n = Math.max(s.getMaxRows() - 1, 1);
  s.getRange(2, 1, n, w).clearContent();
  s.getRange(2, NC + 1, n, 3).clearDataValidations();
  if (rows.length) { s.getRange(2, 1, rows.length, w).setValues(rows); s.getRange(2, NC + 1, rows.length, 3).insertCheckboxes(); }
}

/* เปิด URL เว็บแอปในเบราว์เซอร์เพื่อทดสอบว่า deploy ถูกต้อง */
function doGet() {
  const a = sh(T_USER).getRange(2, 1, Math.max(sh(T_USER).getMaxRows() - 1, 1), 1).getValues();
  return out({ ok: true, msg: 'API พร้อมใช้งาน', students: a.filter(r => r[0] !== '').length });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const q = JSON.parse(e.postData.contents), A = ACT[q.action];
    if (!A) return out({ ok: false, msg: 'ไม่รู้จักคำสั่ง' });
    return out(A(q));
  } catch (err) { return out({ ok: false, msg: err.auth ? err.message : 'เกิดข้อผิดพลาด: ' + err.message, auth: err.auth }); }
  finally { lock.releaseLock(); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const nextRow = s => {                                   // แถวว่างถัดไป นับจากคอลัมน์อีเมลเท่านั้น
  const a = s.getRange(1, 1, s.getMaxRows(), 1).getValues(); let n = 1;
  for (let i = a.length - 1; i >= 0; i--) if (a[i][0] !== '') { n = i + 1; break; }
  if (n + 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 100);
  return n + 1;
};
const sh = n => SpreadsheetApp.getActive().getSheetByName(n);
const hash = (pw, salt) => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
const status = r => r[NC + 2] === true ? 'ยืนยันสถานะนักศึกษา' : r[NC + 1] === true ? 'ตรวจสอบแล้ว' : r[NC] === true ? 'กำลังตรวจสอบ' : 'รอตรวจสอบ';

function find(token) {                                   // คืน [แถวที่, ข้อมูลแถว]
  if (!token) return null;
  const s = sh(T_USER), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][3] === token) return [i + 1, v[i]];
  return null;
}
const need = q => { const f = find(q.token); if (!f) throw Object.assign(new Error('เซสชันหมดอายุ'), { auth: 1 }); return f; };

const ACT = {
  register(q) {
    const s = sh(T_USER), email = String(q.email || '').trim().toLowerCase();
    if (!/^\S+@\S+\.\S+$/.test(email)) return { ok: false, msg: 'อีเมลไม่ถูกต้อง' };
    if (String(q.pw || '').length < 8) return { ok: false, msg: 'รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร' };
    if (s.getDataRange().getValues().some((r, i) => i && r[0] === email)) return { ok: false, msg: 'อีเมลนี้ถูกใช้แล้ว' };
    const salt = Utilities.getUuid(), token = Utilities.getUuid(), row = new Array(NC).fill('');
    row[0] = email; row[1] = hash(q.pw, salt); row[2] = salt; row[3] = token; row[4] = new Date();
    ['prefix','firstTh','lastTh'].forEach(k => row[HEAD.indexOf(k)] = q[k] || '');
    const r = nextRow(s);
    s.getRange(r, 1, 1, NC + 3).setValues([[...row, false, false, false]]);
    s.getRange(r, NC + 1, 1, 3).insertCheckboxes();
    return { ok: true, token };
  },
  login(q) {
    const v = sh(T_USER).getDataRange().getValues(), email = String(q.email || '').trim().toLowerCase();
    for (let i = 1; i < v.length; i++) if (v[i][0] === email) {
      if (hash(q.pw, v[i][2]) !== v[i][1]) break;
      const token = Utilities.getUuid(); sh(T_USER).getRange(i + 1, 4).setValue(token);
      return { ok: true, token };
    }
    return { ok: false, msg: 'อีเมลหรือรหัสผ่านไม่ถูกต้อง' };
  },
  me(q) {
    let f; try { f = need(q); } catch (e) { return { ok: false, auth: 1, msg: e.message }; }
    const r = f[1], profile = {}; KEYS.forEach(k => profile[k] = String(r[HEAD.indexOf(k)] ?? ''));
    const apps = sh(T_APP).getDataRange().getValues().slice(1).filter(a => a[1] === r[0]).reverse()
      .map(a => ({ no: a[0], round: a[2], choices: a[3], status: status(r) === 'รอตรวจสอบ' ? 'ส่งใบสมัครแล้ว' : status(r) }));
    const gallery = sh(T_GAL).getDataRange().getValues().slice(1).filter(g => g[1] === r[0]).reverse().map(g => ({ id: g[0], title: g[2], url: g[3] }));
    return { ok: true, email: r[0], profile, files: { photo: r[5] }, gallery, apps, status: status(r) };
  },
  saveProfile(q) {
    const [row] = need(q), s = sh(T_USER), p = q.profile || {};
    KEYS.forEach(k => { if (k in p) s.getRange(row, HEAD.indexOf(k) + 1).setValue(String(p[k]).slice(0, 200)); });
    return { ok: true };
  },
  upload(q) {
    const [row, r] = need(q);
    const url = save(q.data, r[0] + '_photo_' + Date.now()); sh(T_USER).getRange(row, 6).setValue(url);
    return { ok: true, url };
  },
  gAdd(q) {
    const r = need(q)[1], id = Utilities.getUuid().slice(0, 8), url = save(q.data, r[0] + '_gal_' + id);
    sh(T_GAL).appendRow([id, r[0], String(q.title || '').slice(0, 80), url, new Date()]);
    return { ok: true, item: { id, title: q.title, url } };
  },
  gDel(q) {
    const r = need(q)[1], s = sh(T_GAL), v = s.getDataRange().getValues();
    for (let i = v.length - 1; i > 0; i--) if (v[i][0] === q.id && v[i][1] === r[0]) { s.deleteRow(i + 1); break; }
    return { ok: true };
  },
  apply(q) {
    const r = need(q)[1], s = sh(T_APP), no = 'SBU70-' + ('00000' + s.getLastRow()).slice(-5);
    const choices = (q.choices || []).slice(0, 3).map((c, i) => (i + 1) + '. ' + c.fac + ' / ' + c.prog).join('\n');
    s.appendRow([no, r[0], q.round, choices, new Date()]);
    return { ok: true, app: { no, round: q.round, choices, status: 'ส่งใบสมัครแล้ว' } };
  }
};

function save(dataUrl, name) {                            // บันทึกรูปลง Drive แล้วคืนลิงก์ภาพ
  const m = /^data:(image\/[\w+.-]+);base64,(.+)$/.exec(dataUrl || '');
  if (!m) throw new Error('ไฟล์ภาพไม่ถูกต้อง');
  const file = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER'))
    .createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
}
