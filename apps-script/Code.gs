/* บทเรียนออนดีมานด์ วิทยาศาสตร์โลก ม.4 · ติดตั้งครั้งเดียวใน Google Sheet ของครู
   1) เปิด Google Sheet ใหม่ > ส่วนขยาย > Apps Script
   2) วางโค้ดนี้ในไฟล์ Code.gs แทนของเดิม
   3) กด + (Add a file) > HTML สร้างไฟล์ชื่อ index แล้ววางเนื้อหา index.html (หน้าหลัก)
      และไฟล์ lesson1, lesson2, ... วางเนื้อหา lesson1.html, lesson2.html, ... (ด่านไหนยังไม่มีไฟล์ จะขึ้นว่า "เร็ว ๆ นี้")
   4) ใส่ลิงก์คลิปของแต่ละด่านใน COURSE ข้างล่าง (คลิปใน Google Drive ตั้งแชร์ "ทุกคนที่มีลิงก์")
   5) Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone > Deploy > อนุญาตสิทธิ์
      แก้โค้ดภายหลัง: Deploy > Manage deployments > แก้ไข (ดินสอ) > Version: New version > Deploy (ลิงก์เดิมใช้ต่อได้)
   6) แปะลิงก์ Web app ลิงก์เดียวใน Google Classroom: นักเรียนเลือกชื่อครั้งเดียว เรียนทีละด่าน ผ่านแล้วปลดล็อกด่านถัดไป
   แท็บ "ผลการเรียน" = ข้อมูลดิบ, แท็บ "สรุปรายคน" = นักเรียน x ด่าน อัปเดตทุกครั้งที่มีคนส่ง
   7) หน้าครู: เปิด <ลิงก์ Web app>?page=teacher แล้วใส่รหัสครู (TEACHER_KEY ข้างล่าง เปลี่ยนก่อน Deploy) ต้องมีไฟล์ HTML ชื่อ teacher
   8) ผู้ทดสอบ: ห้อง "ทดสอบ" เลขที่ 1-5 ใช้ลองเล่นได้ ไม่ปนกับนักเรียน ล้างผลได้จากหน้าครู */
const TEACHER_KEY = 'krupalm2569';   // เปลี่ยนเป็นรหัสของครูเอง
const TEST_CLASS = 'ทดสอบ', TEST_USERS = [1, 2, 3, 4, 5].map((i) => [TEST_CLASS, i, 'ผู้ทดสอบ ' + i]);
const COURSE = [
  { n: 1, unit: 'หิน', id: 'L1 ขนาดผลึก', title: 'ขนาดผลึกกับการเย็นตัวของแมกมา', video: '' },
  { n: 2, unit: 'หิน', id: 'L2 ประเภทหิน', title: 'หิน 3 ประเภท', video: '' },
  { n: 3, unit: 'หิน', id: 'L3 หินแปร', title: 'หินแปรมาจากหินอะไร', video: '' },
  { n: 4, unit: 'หิน', id: 'L4 วัฏจักรหิน', title: 'วัฏจักรหิน', video: '' },
  { n: 5, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L5 การเกิดปิโตรเลียมและถ่านหิน', title: 'การเกิดปิโตรเลียมและถ่านหิน', video: '' },
  { n: 6, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L6 การสำรวจ', title: 'การสำรวจปิโตรเลียมและถ่านหิน', video: '' },
  { n: 7, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L7 การกลั่น', title: 'การกลั่นน้ำมันดิบ', video: '' },
  { n: 8, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L8 การนำไปใช้', title: 'การนำไปใช้และผลกระทบ', video: '' },
];
function page_(html, title) {
  return HtmlService.createHtmlOutput(html).setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function hasFile_(name) { try { HtmlService.createHtmlOutputFromFile(name); return true; } catch (e) { return false; } }
function driveId_(v) { const m = String(v || '').match(/[-\w]{25,}/); return m ? m[0] : ''; }
function doGet(e) {
  const p = (e && e.parameter) || {}, home = ScriptApp.getService().getUrl();
  if (p.page === 'teacher' && hasFile_('teacher')) {
    const html = HtmlService.createHtmlOutputFromFile('teacher').getContent().replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify({ home: home }) + ';</script>');
    return page_(html, 'ครู · ติดตามความคืบหน้า');
  }
  const n = Number(p.l || 0), L = COURSE.find((c) => c.n === n);
  if (L && p.cls && p.no && hasFile_('lesson' + n)) {
    const prog = getProgress(p.cls, p.no), prev = COURSE.find((c) => c.n === n - 1);
    if (!prev || (prog[prev.id] && prog[prev.id].pass)) {            // locked until the previous lesson is passed
      const me = getRoster().find((r) => r.cls === p.cls && String(r.no) === String(p.no));
      if (me) {
        const ctx = { me: { name: me.name, cls: me.cls, no: String(me.no) }, home: home, lesson: L, video: driveId_(L.video), passed: !!(prog[L.id] && prog[L.id].pass), fails: prog[L.id] ? prog[L.id].fails : 0 };
        const html = HtmlService.createHtmlOutputFromFile('lesson' + n).getContent().replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify(ctx) + ';</script>');
        return page_(html, 'ด่าน ' + n + ' · ' + L.title);
      }
    }
  }
  const ctx = { home: home, course: COURSE.map((c) => ({ n: c.n, unit: c.unit, id: c.id, title: c.title, ready: hasFile_('lesson' + c.n) })) };
  const html = HtmlService.createHtmlOutputFromFile('index').getContent().replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify(ctx) + ';</script>');
  return page_(html, 'วิทยาศาสตร์โลก ม.4');
}
function getProgress(cls, no) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ผลการเรียน'), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  for (const r of sh.getDataRange().getValues().slice(1)) {
    if (String(r[3]) !== String(cls) || Number(r[4]) !== Number(no)) continue;
    const c = out[r[1]] || (out[r[1]] = { pass: false, best: 0, max: r[8], tries: 0, fails: 0 });
    c.tries++; if (r[10] !== 'ผ่าน') c.fails++; c.best = Math.max(c.best, Number(r[7])); if (r[10] === 'ผ่าน') c.pass = true;
  }
  return out;
}
function saveResult(d) { record_(d); return 'ok'; }
/* รายชื่อนักเรียน: ใส่ไว้ครั้งแรกในแท็บ "รายชื่อ" (ห้อง, เลขที่, ชื่อ-นามสกุล) ครูแก้ในแท็บนั้นได้เอง */
const ROSTER = /*ROSTER*/[];
function rosterSheet_(ss) {
  let sh = ss.getSheetByName('รายชื่อ');
  if (!sh) { sh = ss.insertSheet('รายชื่อ'); sh.appendRow(['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล']); if (ROSTER.length) sh.getRange(2, 1, ROSTER.length, 3).setValues(ROSTER); }
  if (!sh.getDataRange().getValues().some((r) => r[0] === TEST_CLASS)) sh.getRange(sh.getLastRow() + 1, 1, TEST_USERS.length, 3).setValues(TEST_USERS);   // test users for the teacher
  return sh;
}
function getRoster() {
  const rows = rosterSheet_(SpreadsheetApp.getActiveSpreadsheet()).getDataRange().getValues().slice(1);
  return rows.filter((r) => r[0] && r[2]).map((r) => ({ cls: String(r[0]), no: Number(r[1]), name: String(r[2]) }));
}
const LESSONS = COURSE.map((c) => c.id);
function doPost(e) { record_(JSON.parse(e.postData.contents)); return ContentService.createTextOutput('ok'); }
function record_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('ผลการเรียน') || ss.insertSheet('ผลการเรียน');
    if (sh.getLastRow() === 0) sh.appendRow(['เวลา', 'ด่าน', 'ชื่อ', 'ห้อง', 'เลขที่', 'คะแนนเกม', 'เต็ม', 'คะแนนด่านเช็ก', 'เต็ม', 'ครั้งที่ทำ', 'ผ่าน']);
    sh.appendRow([new Date(), d.lesson, d.name, d.cls, String(d.no), d.game, d.gameMax, d.quiz, d.quizMax, d.tries, d.pass ? 'ผ่าน' : 'ยังไม่ผ่าน']);
    summarize_(ss);
  } finally { lock.releaseLock(); }
}
function collect_(ss) {   // every roster student (and anyone who sent a result) with per-lesson results
  const sh = ss.getSheetByName('ผลการเรียน'), rows = sh && sh.getLastRow() > 1 ? sh.getDataRange().getValues().slice(1) : [], who = {};
  for (const r of rosterSheet_(ss).getDataRange().getValues().slice(1)) if (r[0] && r[2]) who[r[0] + '|' + Number(r[1])] = { cls: String(r[0]), no: Number(r[1]), name: String(r[2]), last: '', L: {} };
  for (const r of rows) {
    const key = r[3] + '|' + Number(r[4]);
    const p = who[key] || (who[key] = { cls: String(r[3]), no: Number(r[4]), name: r[2], last: '', L: {} });
    if (!p.name) p.name = r[2]; if (!p.last || r[0] > p.last) p.last = r[0];
    const c = p.L[r[1]] || (p.L[r[1]] = { pass: false, best: 0, max: Number(r[8]), tries: 0, fails: 0, first: Number(r[7]) });   // rows are in time order: the first row is the first attempt
    c.tries++; if (r[10] !== 'ผ่าน') c.fails++; c.best = Math.max(c.best, Number(r[7])); if (r[10] === 'ผ่าน') c.pass = true;
  }
  // coursework score = the first attempt of each lesson (retries only unlock the next lesson); each lesson's max comes from the data
  const maxOf = {}; for (const r of rows) maxOf[r[1]] = Number(r[8]) || maxOf[r[1]] || 0;
  const full = LESSONS.reduce((a, l) => a + (maxOf[l] || 10), 0);
  const k = (p) => (p.cls === TEST_CLASS ? '\uffff' : '') + p.cls;   // test users last
  const people = Object.values(who).sort((a, b) => k(a) < k(b) ? -1 : k(a) > k(b) ? 1 : a.no - b.no);
  // penalty: from the 3rd failed attempt on, 1 point off per failed attempt (never below 0)
  people.forEach((p) => { for (const l in p.L) { const c = p.L[l]; c.pen = Math.max(0, c.fails - 2); c.net = Math.max(0, c.first - c.pen); } });
  people.forEach((p) => {
    p.got = LESSONS.reduce((a, l) => a + (p.L[l] ? p.L[l].net : 0), 0); p.full = full;
    p.passed = LESSONS.filter((l) => p.L[l] && p.L[l].pass).length; p.pct = full ? Math.round(p.got * 1000 / full) / 10 : 0;
  });
  return { people, rows, sh };
}
function summarize_(ss) {
  const { people } = collect_(ss);
  const out = [['ห้อง', 'เลขที่', 'ชื่อ'].concat(LESSONS, ['ผ่านแล้ว (ด่าน)', 'คะแนนเก็บ (ครั้งแรก − หัก)', 'เต็ม', 'ร้อยละ', 'เข้าเรียนล่าสุด'])];
  people.forEach((p) => {
    const cells = LESSONS.map((l) => { const c = p.L[l]; return !c ? '' : (c.pass ? '✅ ' : '⏳ ') + `${c.net}/${c.max}` + (c.pen ? ` (หัก ${c.pen})` : '') + (c.tries > 1 ? ` (${c.tries} ครั้ง)` : ''); });
    out.push([p.cls, p.no, p.name].concat(cells, [p.passed, p.got, p.full, p.pct, p.last]));
  });
  const sm = ss.getSheetByName('สรุปรายคน') || ss.insertSheet('สรุปรายคน');
  sm.clearContents(); sm.getRange(1, 1, out.length, out[0].length).setValues(out);
  sm.setFrozenRows(1); sm.setFrozenColumns(3); sm.getRange(1, 1, 1, out[0].length).setFontWeight('bold');
}
/* หน้าครู (?page=teacher) */
function getDashboard(key) {
  if (key !== TEACHER_KEY) throw new Error('รหัสครูไม่ถูกต้อง');
  const { people } = collect_(SpreadsheetApp.getActiveSpreadsheet()), tz = Session.getScriptTimeZone();
  return {
    lessons: COURSE.map((c) => ({ n: c.n, id: c.id, title: c.title })),
    people: people.map((p) => ({ cls: p.cls, no: p.no, name: p.name, got: p.got, full: p.full, pct: p.pct, passed: p.passed,
      last: p.last ? Utilities.formatDate(new Date(p.last), tz, 'd/M HH:mm') : '',
      L: LESSONS.map((l) => p.L[l] ? { pass: p.L[l].pass, first: p.L[l].net, raw: p.L[l].first, pen: p.L[l].pen, fails: p.L[l].fails, best: p.L[l].best, max: p.L[l].max, tries: p.L[l].tries } : null) })),
  };
}
function resetTestUsers(key) {
  if (key !== TEACHER_KEY) throw new Error('รหัสครูไม่ถูกต้อง');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('ผลการเรียน');
    if (sh && sh.getLastRow() > 1) {
      const v = sh.getDataRange().getValues();
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][3]) === TEST_CLASS) sh.deleteRow(i + 1);
    }
    summarize_(ss);
  } finally { lock.releaseLock(); }
  return 'ok';
}
