/* ===== ลงทะเบียนหอพัก studorm — วางต่อท้ายโค้ด Apps Script เดิม ===== */
const DORM_SHEET_ID = '1y0IwNjiTZI5gkQ4KHCTTtVf9kd9JXYtgj7cfSqybFGw'; // ชีทเดิมของเว็บ (จะสร้างแท็บใหม่ชื่อ Dorm ให้เอง)
const DORM_FLOORS = 10, DORM_PER_FLOOR = 12; // แก้จำนวนชั้น / ห้องต่อชั้นได้ (อาคาร A หญิง, อาคาร B ชาย)

function dormRegister_(d) {
  const first = String(d.firstEn || '').trim(), last = String(d.lastEn || '').trim();
  const ok = /^[A-Za-z][A-Za-z.' -]{0,29}$/;
  if (!ok.test(first) || !ok.test(last) || (d.gender !== 'ชาย' && d.gender !== 'หญิง'))
    return { ok: false, msg: 'ข้อมูลไม่ถูกต้อง กรุณาตรวจสอบอีกครั้ง' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(DORM_SHEET_ID);
    let sh = ss.getSheetByName('Dorm');
    if (!sh) { sh = ss.insertSheet('Dorm'); sh.appendRow(['Timestamp', 'First name', 'Last name', 'Gender', 'Faculty', 'Year', 'Building', 'Room']); }
    const rows = sh.getDataRange().getValues().slice(1);
    const same = rows.find(r => String(r[1]).toLowerCase() === first.toLowerCase() && String(r[2]).toLowerCase() === last.toLowerCase());
    if (same) return { ok: true, room: String(same[7]), building: String(same[6]) }; // ลงซ้ำ = ได้ห้องเดิม
    const b = d.gender === 'หญิง' ? 'A' : 'B';
    const used = new Set(rows.filter(r => r[6] === b).map(r => String(r[7])));
    for (let f = 1; f <= DORM_FLOORS; f++) for (let n = 1; n <= DORM_PER_FLOOR; n++) {
      const room = String(f * 100 + n);
      if (!used.has(room)) {
        sh.appendRow([new Date(), first, last, d.gender, String(d.faculty || ''), Number(d.year) || '', b, room]);
        return { ok: true, room: room, building: b };
      }
    }
    return { ok: false, msg: 'ห้องพักเต็มแล้ว' };
  } finally { lock.releaseLock(); }
}
/* ใน doPost เดิม หลังแปลงข้อมูลที่ส่งมาเป็นตัวแปร (เช่น d) ให้เพิ่มบรรทัดนี้:
   if (d.action === 'dormRegister') return ContentService.createTextOutput(JSON.stringify(dormRegister_(d))).setMimeType(ContentService.MimeType.JSON);
   แล้ว Deploy > Manage deployments > แก้ไข > Version: New version */
