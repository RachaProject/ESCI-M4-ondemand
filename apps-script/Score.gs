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
/* scOne_ scSum_ scWorks_ scoreAdmin homeInfo ย้ายไปไฟล์ Extra แล้ว ชุดเก่าที่ครูวางไว้ในไฟล์ Exam/ClassroomScore ไม่ต้องลบ ไฟล์ล่างสุดชนะ */
/* ---------- ครู ---------- */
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
