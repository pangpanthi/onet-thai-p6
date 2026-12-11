/**
 * ภารกิจพิชิต O-NET ภาษาไทย ป.6 — ระบบเก็บประวัติผู้เล่นลง Google Sheet
 * By Pang Panthi (ครูแป้ง)
 *
 * วิธีติดตั้ง: ดู SETUP.md ในโฟลเดอร์เดียวกัน
 * ชีต "ผู้เล่น"  : รายชื่อนักเรียนและ PIN (เก็บแบบเข้ารหัส)
 * ชีต "ผลสอบ"   : ผลสอบทุกครั้ง หนึ่งแถวต่อหนึ่งครั้ง
 * รีเซ็ต PIN    : ลบค่าในคอลัมน์ "PIN (เข้ารหัส)" ของนักเรียนคนนั้น แล้วให้นักเรียนตั้ง PIN ใหม่ตอนเข้าเล่น
 */

const SALT = 'onet-thai-p6';
const PLAYERS = 'ผู้เล่น';
const RESULTS = 'ผลสอบ';

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#FFCD1F');
  }
  return sh;
}
const players_ = () => sheet_(PLAYERS, ['รหัสผู้เล่น', 'ชื่อ–นามสกุล', 'ชั้น', 'ห้อง', 'เลขที่', 'PIN (เข้ารหัส)', 'ลงทะเบียน', 'เข้าเล่นล่าสุด']);
const results_ = () => sheet_(RESULTS, ['วันเวลา', 'ชื่อ–นามสกุล', 'ชั้น', 'ห้อง', 'เลขที่', 'ชุดข้อสอบ', 'โหมด', 'คะแนน', 'คะแนนเต็ม', 'ร้อยละ', 'ข้อที่ถูก', 'จำนวนข้อ', 'ดาว', 'เวลาที่ใช้ (นาที)', 'รหัสผู้เล่น', 'ข้อมูลเต็ม (ห้ามแก้)']);

function hash_(pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + pin, Utilities.Charset.UTF_8);
  return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function findPlayer_(id) {
  const sh = players_();
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === id) return { sh, row: i + 1, data: v[i] };
  return { sh, row: 0 };
}

function checkPin_(id, pin, profile) {
  if (!/^\d{4}$/.test(String(pin)) || !id) return { ok: false, error: 'bad' };
  const f = findPlayer_(id);
  const now = new Date();
  if (!f.row) {
    if (!profile) return { ok: false, error: 'nouser' };
    f.sh.appendRow([id, profile.name, profile.cls, profile.room, profile.no, hash_(pin), now, now]);
    return { ok: true, created: true };
  }
  const stored = f.data[5];
  if (!stored) f.sh.getRange(f.row, 6).setValue(hash_(pin));           // ครูรีเซ็ต PIN แล้ว
  else if (stored !== hash_(pin)) return { ok: false, error: 'pin' };
  f.sh.getRange(f.row, 8).setValue(now);
  return { ok: true };
}

function attemptsOf_(id) {
  const v = results_().getDataRange().getValues();
  const list = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i][14] !== id) continue;
    try { list.push(JSON.parse(v[i][15])); } catch (e) {}
  }
  return list;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    const auth = checkPin_(req.id, req.pin, req.profile);
    if (!auth.ok) return out_(auth);

    if (req.action === 'login') return out_({ ok: true, attempts: attemptsOf_(req.id) });

    if (req.action === 'save') {
      const sh = results_();
      const f = findPlayer_(req.id).data;
      const have = new Set(attemptsOf_(req.id).map(a => String(a.ts)));
      (req.attempts || []).forEach(a => {
        if (have.has(String(a.ts))) return;                              // กันส่งซ้ำ
        sh.appendRow([new Date(a.ts || Date.now()), f[1], f[2], f[3], f[4], a.title, a.timed ? 'สอบจริง' : 'ฝึก',
          a.got, a.max, a.pct, a.correct, a.n, a.stars, Math.round((a.used || 0) / 6) / 10, req.id, JSON.stringify(a)]);
      });
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out_({ ok: true, app: 'onet-thai-p6' });
}
