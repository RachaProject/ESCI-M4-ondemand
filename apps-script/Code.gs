/* บทเรียนออนดีมานด์ ดาราศาสตร์ ม.4 · ติดตั้งครั้งเดียวใน Google Sheet ของครู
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
   8) ผู้ทดสอบ: รหัสนักเรียน 99001-99005 (ห้อง "ทดสอบ") ใช้ลองเล่นได้ ไม่ปนกับนักเรียน ล้างผลได้จากหน้าครู
   9) เข้าระบบ: นักเรียนใส่รหัสนักเรียน 5 หลัก ครั้งแรกตั้งรหัสผ่านเอง (เก็บแบบเข้ารหัสในแท็บซ่อน "รหัสผ่าน")
      ลืมรหัสผ่าน: หน้าครู > ปุ่ม "รีเซ็ตรหัส" ของนักเรียนคนนั้น > นักเรียนตั้งรหัสใหม่ตอนเข้าครั้งถัดไป */
const TEACHER_KEY = 'krupalm2569';   // เปลี่ยนเป็นรหัสของครูเอง
const TEST_CLASS = 'ทดสอบ', TEST_USERS = [1, 2, 3, 4, 5].map((i) => [TEST_CLASS, i, 'ผู้ทดสอบ ' + i, String(99000 + i)]);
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
function file_(name) {   // HTML file by name; also accepts a capitalised name (Index, Teacher, Lesson1)
  for (const n of [name, name.charAt(0).toUpperCase() + name.slice(1)]) { try { return HtmlService.createHtmlOutputFromFile(n).getContent(); } catch (e) {} }
  return null;
}
function hasFile_(name) { return file_(name) !== null; }
function driveId_(v) { const m = String(v || '').match(/[-\w]{25,}/); return m ? m[0] : ''; }
function doGet(e) {
  const p = (e && e.parameter) || {}, home = ScriptApp.getService().getUrl();
  if (p.page === 'teacher' && hasFile_('teacher')) {
    const html = file_('teacher').replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify({ home: home }) + ';</script>');
    return page_(html, 'ครู · ติดตามความคืบหน้า');
  }
  const n = Number(p.l || 0), L = COURSE.find((c) => c.n === n);
  const me = L && p.sid && p.t && hasFile_('lesson' + n) ? who_(p.sid, p.t) : null;   // only a logged-in student (valid token) can open a lesson
  if (me) {
    const prog = getProgress_(me.cls, me.no), prev = COURSE.find((c) => c.n === n - 1);
    if (!prev || (prog[prev.id] && prog[prev.id].pass)) {            // locked until the previous lesson is passed
      {
        const ctx = { me: { name: me.name, cls: me.cls, no: String(me.no) }, sid: me.sid, token: p.t, home: home, lesson: L, video: driveId_(L.video), passed: !!(prog[L.id] && prog[L.id].pass), fails: prog[L.id] ? prog[L.id].fails : 0 };
        const html = file_('lesson' + n).replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify(ctx) + ';</script>');
        return page_(html, 'ด่าน ' + n + ' · ' + L.title);
      }
    }
  }
  const ctx = { home: home, course: COURSE.map((c) => ({ n: c.n, unit: c.unit, id: c.id, title: c.title, ready: hasFile_('lesson' + c.n) })) };
  const html = file_('index').replace('<head>', '<head><script>window.__CTX = ' + JSON.stringify(ctx) + ';</script>');
  return page_(html, 'ดาราศาสตร์ ม.4');
}
/* ส่งช้า: ด่านที่ยังไม่ผ่านเมื่อเลยกำหนดส่ง หักวันละ 10% ของคะแนนด่าน (1 คะแนน) สูงสุด 50% (5 คะแนน)
   หยุดหักวันที่ทำด่านนั้นผ่าน แก้วันกำหนดส่งได้ที่ DUE (ใส่วันถัดจากวันกำหนดส่ง เวลา 00:00) */
const DUE = new Date('2026-12-18T00:00:00+07:00');   // กำหนดส่ง 17 ธ.ค. 2569
const DUE_TEXT = '17 ธ.ค. 2569', LATE_PER_DAY = 1, LATE_CAP = 5;
function lateDays_(t) { const w = t ? new Date(t) : new Date(); return w < DUE ? 0 : (Math.ceil((w - DUE) / 864e5) || 1); }
function latePen_(passAt) { return Math.min(LATE_CAP, lateDays_(passAt) * LATE_PER_DAY); }
function score_(c) {   // fail penalty (from the 3rd fail) + late penalty, never below 0
  c.late = latePen_(c.pass ? c.passAt : null); c.failPen = Math.max(0, c.fails - 2);
  c.pen = c.failPen + c.late; c.net = Math.max(0, c.first - c.pen);
}
function getProgress_(cls, no) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ผลการเรียน'), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  for (const r of sh.getDataRange().getValues().slice(1)) {
    if (String(r[3]) !== String(cls) || Number(r[4]) !== Number(no)) continue;
    const c = out[r[1]] || (out[r[1]] = { pass: false, best: 0, max: Number(r[8]), tries: 0, fails: 0, first: Number(r[7]) });
    c.tries++; if (r[10] !== 'ผ่าน') c.fails++; c.best = Math.max(c.best, Number(r[7])); if (r[10] === 'ผ่าน') { if (!c.pass) c.passAt = r[0]; c.pass = true; }
  }
  for (const k in out) score_(out[k]);   // coursework score, same rule as the teacher summary
  return out;
}
function saveResult(d) {   // the student comes from the token, never from what the page says
  const me = who_(d && d.sid, d && d.token); if (!me) throw new Error('กรุณาเข้าสู่ระบบใหม่');
  record_(Object.assign({}, d, { name: me.name, cls: me.cls, no: me.no })); return 'ok';
}
/* เข้าระบบด้วยรหัสนักเรียน + รหัสผ่านที่นักเรียนตั้งเอง */
function secret_() {
  const pr = PropertiesService.getScriptProperties(); let k = pr.getProperty('SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('SECRET', k); }
  return k;
}
function hex_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map((b) => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function pwSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName('รหัสผ่าน');
  if (!sh) { sh = ss.insertSheet('รหัสผ่าน'); sh.appendRow(['รหัสนักเรียน', 'hash', 'salt', 'ตั้งเมื่อ']); sh.hideSheet(); }
  return sh;
}
function pwRow_(sid) { const v = pwSheet_().getDataRange().getValues(); for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(sid)) return { i: i + 1, hash: v[i][1], salt: v[i][2], ver: String(v[i][3]) }; return null; }
function student_(sid) { sid = String(sid || '').trim(); return sid ? getRoster_().find((r) => r.sid === sid) || null : null; }
function token_(sid, ver) { return hex_(secret_() + '|' + sid + '|' + ver).slice(0, 40); }
function who_(sid, token) {   // valid session -> roster entry, else null (a password reset makes old tokens invalid)
  const st = student_(sid), pw = st && pwRow_(st.sid);
  return pw && token && token_(st.sid, pw.ver) === String(token) ? st : null;
}
function session_(st, pw) { return { me: { sid: st.sid, name: st.name, cls: st.cls, no: String(st.no) }, token: token_(st.sid, pw.ver) }; }
function checkId(sid) {
  const st = student_(sid); if (!st) throw new Error('ไม่พบรหัสนักเรียนนี้ ตรวจสอบอีกครั้ง หรือแจ้งครู');
  return { name: st.name, cls: st.cls, no: st.no, hasPw: !!pwRow_(st.sid) };
}
function setPassword(sid, pw) {
  const st = student_(sid); if (!st) throw new Error('ไม่พบรหัสนักเรียนนี้');
  pw = String(pw || ''); if (pw.length < 4) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 4 ตัว');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (pwRow_(st.sid)) throw new Error('รหัสนี้ตั้งรหัสผ่านไว้แล้ว ถ้าลืมให้แจ้งครูรีเซ็ต');
    const salt = Utilities.getUuid(), ver = String(Date.now());
    pwSheet_().appendRow([st.sid, hex_(salt + pw), salt, ver]);
    return session_(st, { ver });
  } finally { lock.releaseLock(); }
}
function login(sid, pw) {
  const st = student_(sid), r = st && pwRow_(st.sid);
  if (!r || hex_(r.salt + String(pw || '')) !== r.hash) throw new Error('รหัสนักเรียนหรือรหัสผ่านไม่ถูกต้อง');
  return session_(st, r);
}
function lessonCtx(n, sid, token) {   // for the GitHub site: who is this and is lesson n open for them
  const me = who_(sid, token); if (!me) throw new Error('SESSION');
  const L = COURSE.find((c) => c.n === Number(n)); if (!L) throw new Error('ไม่พบด่านนี้');
  const prog = getProgress_(me.cls, me.no), prev = COURSE.find((c) => c.n === L.n - 1);
  if (prev && !(prog[prev.id] && prog[prev.id].pass)) throw new Error('LOCKED');
  return { me: { name: me.name, cls: me.cls, no: String(me.no) }, sid: me.sid, token: String(token), lesson: L, passed: !!(prog[L.id] && prog[L.id].pass), fails: prog[L.id] ? prog[L.id].fails : 0 };
}
/* API for the web pages hosted on GitHub Pages: POST {fn, args} -> {ok, data | error} */
function doPost(e) {
  const F = { checkId, setPassword, login, myProgress, saveResult, lessonCtx, getDashboard, resetPassword, resetTestUsers,
    examInfo, examStart, examSave, examSubmit, examAdmin, examSet, examReset, examDemo,   // อยู่ในไฟล์ Exam
    homeInfo, scoreAdmin, scoreSet };   // อยู่ในไฟล์ Exam เช่นกัน (ต้นฉบับ Score.gs)
  let out;
  try { const q = JSON.parse(e.postData.contents); if (!F[q.fn]) throw new Error('unknown'); out = { ok: true, data: F[q.fn].apply(null, q.args || []) }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function myProgress(sid, token) {
  const me = who_(sid, token); if (!me) throw new Error('SESSION');
  const p = getProgress_(me.cls, me.no); p._late = { due: DUE_TEXT, days: lateDays_(), perDay: LATE_PER_DAY, cap: LATE_CAP }; return p;
}
/* รายชื่อนักเรียน: แท็บ "รายชื่อ" (ห้อง, เลขที่, ชื่อ-นามสกุล, รหัสนักเรียน) ครูวาง/แก้ในแท็บนั้นเอง ไม่ต้องใส่ในโค้ด */
const ROSTER = /*ROSTER*/[];
function rosterSheet_(ss) {
  let sh = ss.getSheetByName('รายชื่อ');
  if (!sh) { sh = ss.insertSheet('รายชื่อ'); sh.appendRow(['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล', 'รหัสนักเรียน']); sh.getRange('D:D').setNumberFormat('@'); if (ROSTER.length) sh.getRange(2, 1, ROSTER.length, 4).setValues(ROSTER); }
  if (!sh.getDataRange().getValues().some((r) => r[0] === TEST_CLASS)) sh.getRange(sh.getLastRow() + 1, 1, TEST_USERS.length, 4).setValues(TEST_USERS);   // test users for the teacher
  return sh;
}
function getRoster_() {
  const rows = rosterSheet_(SpreadsheetApp.getActiveSpreadsheet()).getDataRange().getValues().slice(1);
  return rows.filter((r) => r[0] && r[2]).map((r) => ({ cls: String(r[0]), no: Number(r[1]), name: String(r[2]), sid: String(r[3] || '').trim() }));
}
const LESSONS = COURSE.map((c) => c.id);
function record_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('ผลการเรียน') || ss.insertSheet('ผลการเรียน');
    if (sh.getLastRow() === 0) sh.appendRow(['เวลา', 'ด่าน', 'ชื่อ', 'ห้อง', 'เลขที่', 'คะแนนเกม', 'เต็ม', 'คะแนนด่านเช็ก', 'เต็ม', 'ครั้งที่ทำ', 'ผ่าน']);
    const EXTRA = ['ออกจากหน้า', 'หมดเวลา (ข้อ)', 'ส่งอัตโนมัติ', 'เวลาต่อข้อ (วินาที)'];   // anti-cheat log, kept for tuning
    if (sh.getLastColumn() < 15) sh.getRange(1, 12, 1, 4).setValues([EXTRA]);
    sh.appendRow([new Date(), d.lesson, d.name, d.cls, String(d.no), d.game, d.gameMax, d.quiz, d.quizMax, d.tries, d.pass ? 'ผ่าน' : 'ยังไม่ผ่าน',
      Number(d.leaves) || 0, Number(d.timeouts) || 0, d.auto ? 'ใช่' : '', String(d.qtimes || '')]);
    summarize_(ss);
  } finally { lock.releaseLock(); }
}
function collect_(ss) {   // every roster student (and anyone who sent a result) with per-lesson results
  const sh = ss.getSheetByName('ผลการเรียน'), rows = sh && sh.getLastRow() > 1 ? sh.getDataRange().getValues().slice(1) : [], who = {};
  for (const r of rosterSheet_(ss).getDataRange().getValues().slice(1)) if (r[0] && r[2]) who[r[0] + '|' + Number(r[1])] = { cls: String(r[0]), no: Number(r[1]), name: String(r[2]), sid: String(r[3] || ''), last: '', L: {} };
  for (const r of rows) {
    const key = r[3] + '|' + Number(r[4]);
    const p = who[key] || (who[key] = { cls: String(r[3]), no: Number(r[4]), name: r[2], last: '', L: {} });
    if (!p.name) p.name = r[2]; if (!p.last || r[0] > p.last) p.last = r[0];
    const c = p.L[r[1]] || (p.L[r[1]] = { pass: false, best: 0, max: Number(r[8]), tries: 0, fails: 0, first: Number(r[7]) });   // rows are in time order: the first row is the first attempt
    c.tries++; if (r[10] !== 'ผ่าน') c.fails++; c.best = Math.max(c.best, Number(r[7])); if (r[10] === 'ผ่าน') { if (!c.pass) c.passAt = r[0]; c.pass = true; }
    c.leaves = (c.leaves || 0) + (Number(r[11]) || 0); if (r[13] === 'ใช่') c.autos = (c.autos || 0) + 1;
    if (c.tries === 1 && r[14]) { const t = String(r[14]).split(' ').map(Number); c.avgT = Math.round(t.reduce((x, y) => x + y, 0) / t.length * 10) / 10; }
  }
  // coursework score = the first attempt of each lesson (retries only unlock the next lesson); each lesson's max comes from the data
  const maxOf = {}; for (const r of rows) maxOf[r[1]] = Number(r[8]) || maxOf[r[1]] || 0;
  const full = LESSONS.reduce((a, l) => a + (maxOf[l] || 10), 0);
  const k = (p) => (p.cls === TEST_CLASS ? '\uffff' : '') + p.cls;   // test users last
  const people = Object.values(who).sort((a, b) => k(a) < k(b) ? -1 : k(a) > k(b) ? 1 : a.no - b.no);
  // penalty: from the 3rd failed attempt on, 1 point off per failed attempt (never below 0)
  people.forEach((p) => { for (const l in p.L) score_(p.L[l]); });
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
  const hasPw = {}; pwSheet_().getDataRange().getValues().slice(1).forEach((r) => { hasPw[String(r[0])] = true; });
  return {
    lessons: COURSE.map((c) => ({ n: c.n, id: c.id, title: c.title })),
    people: people.map((p) => ({ cls: p.cls, no: p.no, name: p.name, sid: p.sid || '', hasPw: !!hasPw[p.sid], got: p.got, full: p.full, pct: p.pct, passed: p.passed,
      last: p.last ? Utilities.formatDate(new Date(p.last), tz, 'd/M HH:mm') : '',
      L: LESSONS.map((l) => p.L[l] ? { pass: p.L[l].pass, first: p.L[l].net, raw: p.L[l].first, pen: p.L[l].pen, late: p.L[l].late, leaves: p.L[l].leaves || 0, autos: p.L[l].autos || 0, avgT: p.L[l].avgT, fails: p.L[l].fails, best: p.L[l].best, max: p.L[l].max, tries: p.L[l].tries } : null) })),
  };
}
function resetPassword(key, sid) {
  if (key !== TEACHER_KEY) throw new Error('รหัสครูไม่ถูกต้อง');
  const r = pwRow_(sid); if (r) pwSheet_().deleteRow(r.i);
  return 'ok';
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
