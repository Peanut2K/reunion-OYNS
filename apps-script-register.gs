// เก็บคำตอบฟอร์มลงทะเบียน Reunion OYNS ลง Google Sheet + เก็บสลิปลงโฟลเดอร์ใน Drive
// รัน setup() หนึ่งครั้งก่อน deploy: สร้างโฟลเดอร์สลิป และเช็กว่าเปิดชีตได้
const HEADERS = ['เวลา', 'ชื่อ', 'รุ่น', 'มากับใคร (ถ้าเป็น +1)', 'พา +1', 'ชื่อ +1', 'มาถึง', 'มาช้ากี่โมง', 'ดื่ม', 'แลกของขวัญ', 'ฝากบอก', 'สลิป', 'เช็กเงินแล้ว', 'รหัส'];

// แท็บ "ลงทะเบียน" ในชีต Reunion OYNS (ใส่ ID จริงใน Apps Script เท่านั้น อย่า commit เพราะ repo นี้เป็นสาธารณะ)
const SHEET_ID = 'PUT_SHEET_ID_HERE';

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER')) props.setProperty('FOLDER', DriveApp.createFolder('Reunion OYNS สลิป').getId());
  console.log(SpreadsheetApp.openById(SHEET_ID).getSheetByName('ลงทะเบียน').getRange('A1:N1').getValues()[0].join(' | '));
}

// stop guest text like "=IMPORTXML(...)" from running as a formula in the sheet
const safe = v => { const s = String(v || '').slice(0, 500); return /^[=+\-@]/.test(s) ? "'" + s : s; };
const reply = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

// หน้าเว็บเรียกอันนี้เพื่อโชว์จำนวนคน ส่งแค่ตัวเลข ไม่ส่งชื่อ
function doGet() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('ลงทะเบียน');
  const count = sh.getRange(2, 2, sh.getMaxRows() - 1, 1).getValues().filter(r => String(r[0]).trim() !== '').length;
  return reply({ ok: true, count });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const d = JSON.parse(e.postData.contents);
    if (d.form !== 'register' || !d.name || !d.id) return reply({ ok: false, error: 'bad request' });
    if (!d.slip || !/^image\//.test(d.slip.type) || d.slip.data.length > 7.5e6) return reply({ ok: false, error: 'bad slip' });
    const props = PropertiesService.getScriptProperties();
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('ลงทะเบียน');
    const ids = sh.getRange(1, 14, sh.getMaxRows(), 1).getValues().map(r => String(r[0]));
    if (ids.includes(String(d.id))) return reply({ ok: true, duplicate: true }); // retry of an answer already saved
    const names = sh.getRange(1, 2, sh.getMaxRows(), 1).getValues();
    let row = 2;
    while (row <= names.length && names[row - 1][0] !== '') row++;   // checkboxes make getLastRow() useless
    if (row > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    const blob = Utilities.newBlob(Utilities.base64Decode(d.slip.data), d.slip.type, String(d.name).slice(0, 60) + ' - ' + String(d.slip.name).slice(0, 80));
    const slip = DriveApp.getFolderById(props.getProperty('FOLDER')).createFile(blob).getUrl();
    sh.getRange(row, 1, 1, 12).setValues([[new Date(), safe(d.name), safe(d.gen), safe(d.host), safe(d.plus), safe(d.plusWho),
      d.going === 'มาช้า' ? 'มาช้า' : 'ตรงเวลา', safe(d.late), safe(d.drink), safe(d.gift), safe(d.note), slip]]);
    sh.getRange(row, 14).setValue(safe(d.id));
    SpreadsheetApp.flush();
    return reply({ ok: true });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
