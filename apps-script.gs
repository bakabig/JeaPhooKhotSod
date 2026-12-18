// วางโค้ดนี้ใน Google Sheets > ส่วนขยาย > Apps Script
// แล้ว Deploy เป็น Web app (Execute as: Me, Who has access: Anyone)
// ชีตจะถูกสร้างให้อัตโนมัติ: ออเดอร์, ประวัติ, ร้องเรียน

const HEAD = {
  'ออเดอร์': ['เวลาบันทึก', 'วัน', 'คิว', 'ชื่อลูกค้า', 'เบอร์', 'ตะกร้า', 'รายการ', 'ขนาด', 'วิธีทำ', 'น้ำหนัก (กก.)', 'ราคา/กก.', 'ราคา', 'คนรับออเดอร์', 'สถานะ'],
  'ประวัติ': ['เวลา', 'วัน', 'ผู้ทำ', 'การกระทำ', 'รายละเอียด'],
  'ร้องเรียน': ['เวลา', 'วัน', 'คิว', 'ชื่อ', 'เบอร์', 'เรื่อง', 'รายละเอียด', 'การแก้ไข / คืนเงิน', 'ผู้ดูแล']
};

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEAD[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD[name].length).setFontWeight('bold');
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = JSON.parse(e.postData.contents);
    const orders = [], logs = [], fixes = [];
    (Array.isArray(rows) ? rows : [rows]).forEach(function (x) {
      if (x.k === 'order') {
        orders.push([new Date(x.t), "'" + x.day, x.q, x.name, "'" + (x.phone || ''), x.no, x.item, x.size, x.method, x.w, x.ppk, x.price, x.by, 'ปกติ']);
      } else if (x.k === 'edit' || x.k === 'del') {
        fixes.push(x);
      } else if (x.k === 'log') {
        logs.push([new Date(x.t), "'" + x.day, x.by, x.act, x.detail]);
      }
    });
    if (orders.length) { const s = sheet_('ออเดอร์'); s.getRange(s.getLastRow() + 1, 1, orders.length, orders[0].length).setValues(orders); }
    if (fixes.length) {
      const s = sheet_('ออเดอร์'), v = s.getDataRange().getValues();
      fixes.forEach(function (x) {
        for (let r = v.length - 1; r >= 1; r--) {
          if (String(v[r][1]) === String(x.day) && String(v[r][2]) === String(x.q) && String(v[r][5]) === String(x.no)) {
            if (x.k === 'del') s.getRange(r + 1, 14).setValue('ลบ: ' + x.why);
            else { s.getRange(r + 1, 8, 1, 2).setValues([[x.size, x.method]]); s.getRange(r + 1, 10, 1, 3).setValues([[x.w, x.ppk, x.price]]); s.getRange(r + 1, 14).setValue('แก้ไขแล้ว'); }
            break;
          }
        }
      });
    }
    if (logs.length) { const s = sheet_('ประวัติ'); s.getRange(s.getLastRow() + 1, 1, logs.length, logs[0].length).setValues(logs); }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// หน้าแบบฟอร์มที่ลูกค้าเปิดจาก QR code บนใบรวม
function doGet(e) {
  const p = e.parameter || {};
  const t = HtmlService.createTemplate(FORM_HTML);
  t.q = p.q || '';
  t.d = p.d || '';
  return t.evaluate()
    .setTitle('แจ้งปัญหา / ติชม')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function submitComplaint(f) {
  const topic = String(f.topic || '').slice(0, 100);
  const detail = String(f.detail || '').slice(0, 2000);
  if (!topic) throw new Error('กรุณาเลือกเรื่อง');
  sheet_('ร้องเรียน').appendRow([new Date(), String(f.d || '').slice(0, 20), String(f.q || '').slice(0, 10),
    String(f.name || '').slice(0, 100), "'" + String(f.phone || '').slice(0, 20), topic, detail, '', '']);
  return 'ok';
}

const FORM_HTML = `<!DOCTYPE html><html><head><base target="_top"><style>
body{font:16px/1.5 system-ui,sans-serif;margin:0;background:#f4f8fb;color:#0b2236}
main{max-width:480px;margin:0 auto;padding:20px}h1{font-size:24px;margin:0 0 4px}
label{display:block;margin-top:14px;font-weight:600}
input,select,textarea{width:100%;box-sizing:border-box;font:inherit;padding:10px;border:2px solid #d6e2ec;border-radius:10px;margin-top:4px;background:#fff}
button{width:100%;margin-top:18px;padding:14px;font:inherit;font-size:18px;font-weight:700;border:0;border-radius:12px;background:#ff6b4a;color:#fff}
#ok{display:none;background:#e3f6ec;padding:16px;border-radius:12px;margin-top:16px}
</style></head><body><main>
<h1>แจ้งปัญหา / ติชม</h1><p>คิว <b><?= q ?></b></p>
<form id="f">
<input type="hidden" name="q" value="<?= q ?>"><input type="hidden" name="d" value="<?= d ?>">
<label>เรื่อง<select name="topic" required>
<option value="">เลือก</option><option>ของไม่สด</option><option>ทำผิดวิธี</option><option>น้ำหนักไม่ตรง</option>
<option>รอนาน</option><option>ราคาไม่ถูกต้อง</option><option>ชมเชย</option><option>อื่นๆ</option></select></label>
<label>รายละเอียด<textarea name="detail" rows="4"></textarea></label>
<label>ชื่อ (ไม่บังคับ)<input name="name"></label>
<label>เบอร์โทร (ไม่บังคับ ถ้าอยากให้ร้านติดต่อกลับ)<input name="phone" inputmode="tel"></label>
<button id="b">ส่ง</button></form>
<div id="ok">ขอบคุณครับ ร้านได้รับเรื่องแล้ว</div>
<script>
document.getElementById('f').addEventListener('submit',function(ev){ev.preventDefault();
var b=document.getElementById('b');b.disabled=true;b.textContent='กำลังส่ง...';
google.script.run.withSuccessHandler(function(){document.getElementById('f').style.display='none';document.getElementById('ok').style.display='block'})
.withFailureHandler(function(err){b.disabled=false;b.textContent='ส่ง';document.getElementById('ok').style.display='block';document.getElementById('ok').textContent='ส่งไม่สำเร็จ: '+err.message})
.submitComplaint(this);});
</script></main></body></html>`;
