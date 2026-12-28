/* ===== ผลการเรียนรวม · ก่อนกลางภาค 25 + กลางภาค 20 = 45 =====
   ออนดีมานด์ 10 (ระบบคิดเอง) · Google Classroom 5 (แท็บ "งานคลาสรูม") · แล็บแร่ 10 = กลุ่ม 7 + รายคน 3 (แท็บ "คะแนนอื่น") · กลางภาค 20 (ระบบคิดเอง)
   สองแท็บนี้ระบบสร้างให้ตอนครูเปิดแท็บ "คะแนนรวม" ครั้งแรก มีรายชื่อครบ และระบบไม่แก้คะแนนที่ครูกรอก ช่องว่าง = รอครูลงคะแนน ไม่ใช่ 0 */
const SC = { ond: 10, cr: 5, labG: 7, labI: 3, mid: 20 }, SC_TAB = 'คะแนนอื่น', CR_TAB = 'งานคลาสรูม', SC_PASS = { ond: 5, mid: 10 };
const CR_WORD = { 'ส่งแล้ว': 1, 'ส่งช้า': 0.5, 'ไม่ส่ง': 0, 'ยังไม่ส่ง': 0 };   // ใช้กับงานที่ไม่มีคะแนนเต็ม
const CR_ROWS = ['คะแนนเต็ม (ว่าง = ดูแค่ส่งหรือไม่ส่ง)', 'กำหนดส่ง', 'ห้องที่สั่ง (ว่าง = ทุกห้อง)', 'นับคะแนนไหม (นับ / ไม่นับ / นับในแล็บ) ว่าง = ซ่อนจากนักเรียน'];
const sc1_ = (x) => Math.round(x * 10 + 1e-6) / 10;
const scTxt_ = (v) => v instanceof Date ? Utilities.formatDate(v, 'Asia/Bangkok', 'd/M/yyyy') : String(v == null ? '' : v).trim();
function scShow_() { return PropertiesService.getScriptProperties().getProperty('SC_SHOW') === '1'; }
function scVals_(name) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); return sh && sh.getLastRow() ? sh.getDataRange().getValues() : []; }

function scTabs_() {   // make the two tabs, then only add students who are missing
  const ss = SpreadsheetApp.getActiveSpreadsheet(), roster = getRoster_(), head = ['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล', 'รหัสนักเรียน'];
  [SC_TAB, CR_TAB].forEach((name) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name); sh.getRange(1, 1, 1, 4).setValues([head]); sh.setFrozenColumns(4);
      if (name === SC_TAB) { sh.getRange(1, 5, 1, 2).setValues([['แล็บกลุ่ม (เต็ม ' + SC.labG + ')', 'แล็บรายคน (เต็ม ' + SC.labI + ')']]); sh.setFrozenRows(1); }
      else { sh.getRange(2, 1, 4, 1).setValues(CR_ROWS.map((t) => [t])); sh.getRange(3, 5, 3, 20).setNumberFormat('@'); sh.setFrozenRows(5); }
      sh.getRange('D:D').setNumberFormat('@'); sh.getRange(1, 1, 1, 24).setFontWeight('bold');
    }
    const have = {}; sh.getDataRange().getValues().forEach((r) => { have[scTxt_(r[3])] = 1; });
    const add = roster.filter((p) => p.sid && !have[p.sid]).map((p) => [p.cls, p.no, p.name, p.sid]);
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
  });
}
function scLab_() {   // sid -> { g, i }; a number outside the range is reported to the teacher and never shown
  const by = {}, bad = [];
  scVals_(SC_TAB).slice(1).forEach((r) => {
    const sid = scTxt_(r[3]); if (!sid) return;
    const rd = (v, max, what) => { const t = scTxt_(v); if (t === '') return null; const n = Number(t); if (v instanceof Date || !isFinite(n) || n < 0 || n > max) { bad.push(r[0] + ' เลขที่ ' + r[1] + ' · ' + what + ' "' + t + '" ต้องเป็น 0–' + max); return null; } return n; };
    by[sid] = { g: rd(r[4], SC.labG, 'แล็บกลุ่ม'), i: rd(r[5], SC.labI, 'แล็บรายคน') };
  });
  return { by: by, bad: bad };
}
const scRoom_ = (s) => (String(s).match(/\d+\/\d+/g) || []);
function scClass_() {   // the list of Classroom works and each student's cells
  const v = scVals_(CR_TAB), works = [], by = {}, bad = []; if (v.length < 5) return { works: works, by: by, bad: bad };
  for (let c = 4; c < v[0].length; c++) {
    const name = scTxt_(v[0][c]); if (!name) continue; const f = scTxt_(v[1][c]), full = Number(f), use = scTxt_(v[4][c]);
    if (f && !(full > 0)) bad.push('งาน "' + name + '" · คะแนนเต็ม "' + f + '" ไม่ใช่ตัวเลข');
    works.push({ c: c, name: name, full: full > 0 ? full : null, badFull: !!f && !(full > 0), due: scTxt_(v[2][c]), rooms: scRoom_(scTxt_(v[3][c])), roomText: scTxt_(v[3][c]), use: use, count: use === 'นับ' });
  }
  v.slice(5).forEach((r) => { const sid = scTxt_(r[3]); if (sid) by[sid] = r; });
  return { works: works, by: by, bad: bad };
}
function scWorks_(C, me, bad) {   // one student's works: r = 0..1 when graded, null while waiting
  const row = C.by[me.sid] || [], room = scRoom_(me.cls)[0];
  return C.works.filter((w) => w.use && (!w.rooms.length || !room || w.rooms.indexOf(room) >= 0)).map((w) => {
    const raw = row[w.c], t = scTxt_(raw), n = Number(t), o = { name: w.name, full: w.full, due: w.due, use: w.use, count: w.count, r: null, t: 'รอครูตรวจ' };
    if (t === '') return o; if (t === '-' || t === 'ยกเว้น') { o.t = 'ยกเว้น'; o.count = false; return o; }
    if (t in CR_WORD) { o.t = t; if (w.badFull) return o; if (!w.full || CR_WORD[t] === 0) o.r = CR_WORD[t]; else o.t = t + ' รอครูตรวจ'; return o; }
    if (raw instanceof Date || !isFinite(n) || !w.full || n < 0 || n > w.full) { if (bad) bad.push(me.cls + ' เลขที่ ' + me.no + ' · งาน "' + w.name + '" ช่อง "' + t + '" อ่านไม่ได้'); return o; }
    o.r = n / w.full; o.t = n + '/' + w.full; return o;
  });
}
function scOne_(L, exam, lab, works) {   // exam = { st, total }; null = not entered yet, never counted as 0
  const got = COURSE.reduce((a, c) => a + (L[c.id] ? L[c.id].net : 0), 0), left = COURSE.filter((c) => !(L[c.id] && L[c.id].pass)).length;
  const cnt = works.filter((w) => w.count), did = cnt.filter((w) => w.r != null), o = { max: SC, ondLeft: left, crDid: did.length, crAll: cnt.length };
  o.ond = sc1_(got / (COURSE.length * 10) * SC.ond);
  o.cr = did.length ? sc1_(did.reduce((a, w) => a + w.r, 0) / did.length * SC.cr) : null;
  o.labG = lab ? lab.g : null; o.labI = lab ? lab.i : null;
  o.midSt = exam.st; o.mid = exam.total == null ? null : exam.total;
  return scSum_(o);
}
function scSum_(o) {
  const ks = ['ond', 'cr', 'labG', 'labI', 'mid'], inn = ks.filter((k) => o[k] != null);
  o.total = sc1_(inn.reduce((a, k) => a + o[k], 0)); o.outOf = inn.reduce((a, k) => a + SC[k], 0); o.full = ks.reduce((a, k) => a + SC[k], 0); o.wait = ks.length - inn.length;
  o.fix = []; if (o.ond < SC_PASS.ond) o.fix.push('ออนดีมานด์'); if (o.mid != null && o.mid < SC_PASS.mid) o.fix.push('กลางภาค');
  return o;
}

/* ---------- นักเรียน: หน้าหลักเรียกครั้งเดียวได้ครบ ---------- */
function homeInfo(sid, token) {
  const me = who_(sid, token); if (!me) throw new Error('SESSION');
  const prog = myProgress(sid, token), out = { prog: prog, exam: null, score: null };
  try { out.exam = examInfo(sid, token); } catch (e) {}
  try {
    const show = scShow_(), x = out.exam, works = scWorks_(scClass_(), me);
    if (!out.exam) return out;
    const s = scOne_(prog, { st: x.state, total: x.result ? x.result.total : null }, scLab_().by[me.sid], works); s.show = show;
    if (!show) { s.cr = s.labG = s.labI = null; s.crDid = 0; works.forEach((w) => { w.r = null; w.t = ''; }); scSum_(s); }   // names of the works stay visible, scores wait for the teacher
    s.works = works; out.score = s;
  } catch (e) {}
  return out;
}

/* ---------- ครู ---------- */
function scoreAdmin(key) {
  exKey_(key); const lock = LockService.getScriptLock(); lock.waitLock(20000); try { scTabs_(); } finally { lock.releaseLock(); }
  const ss = SpreadsheetApp.getActiveSpreadsheet(), lab = scLab_(), C = scClass_(), bad = lab.bad.concat(C.bad), ex = {}, L = {};
  examAdmin(key).people.forEach((p) => { ex[p.sid] = p; });   // also closes papers whose time has run out
  collect_(ss).people.forEach((p) => { if (p.sid) L[p.sid] = p.L; });
  const roster = getRoster_(), people = roster.map((p) => { const e = ex[p.sid] || { st: 'none' }, w = scWorks_(C, p, bad); return Object.assign({ cls: p.cls, no: p.no, name: p.name, sid: p.sid, works: w.map((x) => [x.name, x.t]) }, scOne_(L[p.sid] || {}, { st: e.st, total: e.total }, lab.by[p.sid], w)); });
  return { show: scShow_(), max: SC, classes: roster.map((p) => p.cls).filter((c, i, a) => a.indexOf(c) === i), people: people, bad: bad.slice(0, 30), badN: bad.length, url: ss.getUrl(),
    works: C.works.map((w) => ({ name: w.name, full: w.full, due: w.due, rooms: w.roomText, use: w.use })) };
}
function scoreSet(key, s) { exKey_(key); PropertiesService.getScriptProperties().setProperty('SC_SHOW', s && s.show ? '1' : '0'); return { show: scShow_() }; }

/* ประตูรับคำสั่งจากหน้าเว็บ ชุดใหม่นี้ใช้แทน doPost ในไฟล์ Code ให้เอง (ไฟล์ Exam อยู่ถัดจากไฟล์ Code) จึงไม่ต้องแก้ไฟล์ Code */
function doPost(e) {
  const F = { checkId, setPassword, login, myProgress, saveResult, lessonCtx, getDashboard, resetPassword, resetTestUsers,
    examInfo, examStart, examSave, examSubmit, examAdmin, examSet, examReset, examDemo, homeInfo, scoreAdmin, scoreSet };
  let out;
  try { const q = JSON.parse(e.postData.contents); if (!F[q.fn]) throw new Error('unknown'); out = { ok: true, data: F[q.fn].apply(null, q.args || []) }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
