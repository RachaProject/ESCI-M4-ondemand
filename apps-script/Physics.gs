/* ===== ฟิสิกส์ ม.4/1 4/6 4/7 · สอบกลางภาค + ผลการเรียน =====
   วางเป็นไฟล์ชื่อ Physics ไว้ล่างสุด (ใต้ ClassroomScore) ไม่ต้องแก้ไฟล์อื่น
   คะแนนถึงกลางภาค 45 = แบบทบทวนใน Classroom 15 + ตรวจชีต 10 + สอบกลางภาค 20 (ปรนัย 10 + ข้อเขียน 10)
   แท็บที่ระบบสร้าง: "คะแนนฟิสิกส์" ครูพิมพ์คะแนนตรวจชีต · "งานฟิสิกส์" รายชื่องานและกำหนดส่ง · "ส่งงานฟิสิกส์" ใครส่งเมื่อไร · "สอบฟิสิกส์" ผลสอบ · แท็บซ่อน "ฟิสิกส์รายคน" ห้ามแก้มือ
   ตัวข้อสอบอยู่ใน PhysicsBank.gs ห้ามขึ้น GitHub */
const PX = { rooms: ['4/1', '4/6', '4/7'], min: 90, photoMin: 10, per: 0.5, maxPic: 4, late: 0.7 }, PX_MAX = { rev: 15, sheet: 10, mid: 20 };
const PX_HID = 'ฟิสิกส์รายคน', PX_TAB = 'สอบฟิสิกส์', PX_SC = 'คะแนนฟิสิกส์', PX_WK = 'งานฟิสิกส์', PX_SUB = 'ส่งงานฟิสิกส์', PX_DIR = 'สอบกลางภาค ฟิสิกส์ ม.4';
const PX_ANCHOR = 'แบบฝึกทบทวน - งาน';   // งานนี้มีทุกห้อง: งานอื่นที่อยู่หัวข้อเดียวกันใน Classroom คืองานฟิสิกส์
const PX_POSTED = { '4/1|ทบทวนกฎการอนุรักษ์พลังงาน': '2026-12-11', '4/6|แบบฝึกทบทวน - งาน': '2026-11-13', '4/6|แบบฝึกหัดทบทวน_พลังงานศักย์สปริง': '2026-12-11', '4/6|แบบฝึกหัดทบทวน งานและกำลัง': '2026-11-21',
  '4/7|แบบฝึกทบทวน - งาน': '2026-11-13', '4/7|ทบทวนเรื่องงาน': '2026-11-21', '4/7|แบบฝึกหัดทบทวน_งานกำลังพลังงานจลน์': '2026-12-11', '4/7|ทบทวนพลังงานศักย์โน้มถ่วง': '2026-12-18' };   // วันที่โพสต์จริงตามหน้า Classroom (API ให้แค่วันสร้างร่าง)
const pxProp_ = () => PropertiesService.getScriptProperties();
const pxRoom_ = (me) => { const r = scRoom_(me.cls)[0]; return PX.rooms.indexOf(r) >= 0 ? r : null; };
function pxSet_() { const p = pxProp_(); let open = []; try { open = JSON.parse(p.getProperty('PX_OPEN') || '[]'); } catch (e) {} return { open: open, show: p.getProperty('PX_SHOW') === '1', days: Number(p.getProperty('PX_DAYS')) || 7 }; }
function pxMe_(sid, token) { const me = exMe_(sid, token); if (!pxRoom_(me) && me.cls !== TEST_CLASS) throw new Error('ห้องนี้ไม่ได้เรียนฟิสิกส์'); return me; }

/* ---------- แถวของแต่ละคน ---------- */
const PX_COL = ['รหัสนักเรียน', 'ชุด', 'เริ่ม', 'ลำดับข้อ', 'คำตอบ', 'สถานะ', 'ส่งปรนัย', 'จบ', 'ผลปรนัย', 'รูป', 'คะแนนข้อเขียน'];
function pxSheet_() { const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_HID); if (!sh) { sh = ss.insertSheet(PX_HID); sh.appendRow(PX_COL); sh.getRange('A:B').setNumberFormat('@'); sh.hideSheet(); } return sh; }
const pxObj_ = (r, i) => { const j = (x, d) => x ? JSON.parse(x) : d; return { i: i, sid: String(r[0]), set: scRoom_(r[1])[0] || '', t0: Number(r[2]), paper: j(r[3], null), save: j(r[4], { ans: {}, t: {}, leaves: 0 }), st: String(r[5]), tM: Number(r[6]) || 0, tE: Number(r[7]) || 0, res: j(r[8], null), pic: j(r[9], { 1: [], 2: [] }), mark: j(r[10], {}) }; };
function pxFind_(sid) { const v = pxSheet_().getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(sid)) return pxObj_(v[i], i + 1); return null; }
const pxPut_ = (row, col, val) => pxSheet_().getRange(row.i, col, 1, val.length).setValues([val]);
const pxEnd_ = (row) => row.t0 + PX.min * 60000, pxLast_ = (row) => pxEnd_(row) + PX.photoMin * 60000;

function pxClean_(d) {   // only the numbers the page is allowed to send
  const n = (v, b) => { v = Math.round(Number(v)); return isFinite(v) ? Math.max(0, Math.min(b, v)) : 0; }, o = { ans: {}, t: {}, leaves: n(d && d.leaves, 99), idle: n(d && d.idle, 99), auto: d && d.auto ? 1 : 0, rev: n(d && d.rev, 1e6) };
  for (let k = 0; k < 20; k++) { const a = d && d.ans && d.ans[k]; if (a != null) o.ans[k] = a === -1 ? -1 : n(a, 4); if (d && d.t && d.t[k]) o.t[k] = n(d.t[k], 5400); }
  return o;
}
function pxMerge_(a, b) { const nw = (b.rev || 0) >= (a.rev || 0); return { ans: nw ? Object.assign({}, a.ans, b.ans) : Object.assign({}, b.ans, a.ans), t: nw ? Object.assign({}, a.t, b.t) : a.t, leaves: Math.max(a.leaves || 0, b.leaves), idle: Math.max(a.idle || 0, b.idle || 0), auto: a.auto || b.auto ? 1 : 0, rev: Math.max(a.rev || 0, b.rev || 0) }; }   // a late message never replaces a newer answer
function pxGrade_(row, save) { let ok = 0, blank = 0; const q = {}; row.paper.o.forEach((n, k) => { const a = save.ans[k], hit = a != null && a >= 0 && row.paper.p[k][a] === 0; if (a == null || a < 0) blank++; if (hit) ok++; q[n] = [hit ? 1 : 0, a == null || a < 0 ? -1 : row.paper.p[k][a], save.t[k] || 0]; }); return { ok: ok, mc: ok * PX.per, blank: blank, q: q }; }
function pxLockMc_(row, save, at) { const res = pxGrade_(row, save); pxPut_(row, 5, [JSON.stringify(save), 'wr', at, '', JSON.stringify(res)]); return pxFind_(row.sid); }
function pxTick_(row, me) {   // what the clock has already decided; call inside the lock
  if (row.st === 'mc' && Date.now() > pxEnd_(row) + 20000) row = pxLockMc_(row, row.save, pxEnd_(row));   // 20 s so that the page's own last message arrives first
  if (row.st === 'wr' && Date.now() > pxLast_(row) + 60000) { pxPut_(row, 6, ['done', row.tM, pxLast_(row)]); row = pxFind_(row.sid); pxOut_(row, me); }
  return row;
}
const pxDue_ = (row) => (row.st === 'mc' && Date.now() > pxEnd_(row) + 20000) || (row.st === 'wr' && Date.now() > pxLast_(row) + 60000);
const pxVar_ = (me) => Number(me.no) % 2 === 1 ? 0 : 1;
function pxScore_(row, me) {   // written scores stay null until every sub-part has been marked
  const w = PX_WRITTEN[row.set], out = { mc: row.res ? row.res.mc : null, w: [null, null], total: null };
  w.forEach((x, i) => { const P = x.v[pxVar_(me)].p, m = row.mark[i + 1] || []; if (P.every((p, k) => m[k] != null)) out.w[i] = P.reduce((a, p, k) => a + m[k], 0); });
  if (out.mc != null && out.w[0] != null && out.w[1] != null) out.total = Math.round((out.mc + out.w[0] + out.w[1]) * 10) / 10;
  return out;
}
function pxOut_(row, me) {   // the teacher's readable tab, one line per student
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_TAB);
  if (!sh) { sh = ss.insertSheet(PX_TAB); sh.appendRow(['ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'ชุด', 'ปรนัย (10)', 'ข้อเขียน 1 (5)', 'ข้อเขียน 2 (5)', 'รวม (20)', 'ออกจากหน้า', 'ส่งอัตโนมัติ', 'ไม่ตอบ (ข้อ)', 'ใช้เวลา (นาที)', 'รูปข้อ 1', 'รูปข้อ 2']); sh.getRange('D:D').setNumberFormat('@'); sh.setFrozenRows(1); }
  const s = pxScore_(row, me), b = (x) => x == null ? '' : x, url = (L) => L.map((f) => 'https://drive.google.com/file/d/' + f[1] + '/view').join('\n');
  const line = [me.cls, me.no, me.name, me.sid, 'ม.' + row.set, b(s.mc), b(s.w[0]), b(s.w[1]), b(s.total), row.save.leaves || 0, row.save.auto ? 'ใช่' : '', row.res ? row.res.blank : '', Math.round(((row.tE || Date.now()) - row.t0) / 6000) / 10, url(row.pic[1]), url(row.pic[2])];
  const v = sh.getDataRange().getValues(); let at = 0; for (let i = 1; i < v.length; i++) if (String(v[i][3]) === me.sid) at = i + 1;
  if (at) sh.getRange(at, 1, 1, line.length).setValues([line]); else sh.appendRow(line);
}

/* ---------- นักเรียน: สอบ ---------- */
function pxGive_(row, me) {   // the paper without answers
  const S = PX_BANK[row.set], W = PX_WRITTEN[row.set], fig = {}, use = (f) => { if (f) fig[f] = PX_FIG[f]; return f || null; }, now = Date.now(), o = { id: row.t0, st: row.st, set: row.set, left: pxEnd_(row) - now, photoLeft: pxLast_(row) - now, save: row.save, pic: { 1: row.pic[1].map((f) => f[0]), 2: row.pic[2].map((f) => f[0]) }, maxPic: PX.maxPic };
  if (row.st === 'mc') o.q = row.paper.o.map((n, k) => ({ t: S[n].t, f: use(S[n].f), o: row.paper.p[k].map((i) => S[n].o[i]) }));
  if (row.st !== 'done') o.w = W.map((w) => { const v = w.v[pxVar_(me)]; return { f: use(w.f), t: v.t, p: v.p.map((p) => [p[0], p[1]]) }; });
  o.fig = fig; return o;
}
function physStart(sid, token, set) {   // the same paper comes back after a reload or on another device, and the clock keeps running
  const me = pxMe_(sid, token), test = me.cls === TEST_CLASS;
  const old = pxFind_(me.sid); if (old) return pxGive_(pxDue_(old) ? exLocked_(() => pxTick_(pxFind_(me.sid), me)) : old, me);
  if (!test && pxSet_().open.indexOf(pxRoom_(me)) < 0) throw new Error('CLOSED');
  const s = test ? String(set) : pxRoom_(me); if (!PX_BANK[s]) throw new Error('เลือกชุดข้อสอบก่อน');
  const seq = (n) => { const a = []; for (let i = 0; i < n; i++) a.push(i); return a; }, o = exMix_(seq(20)), paper = JSON.stringify({ o: o, p: o.map(() => exMix_(seq(5))) });
  exLocked_(() => { if (!pxFind_(me.sid)) pxSheet_().appendRow([me.sid, 'ม.' + s, Date.now(), paper, '', 'mc', '', '', '', '', '']); });   // the lock is held only for the write: a whole class starts at once
  return pxGive_(pxFind_(me.sid), me);
}
function physSave(d) { const me = pxMe_(d && d.sid, d && d.token), row = pxFind_(me.sid); if (!row || row.st !== 'mc') return 'closed'; pxPut_(row, 5, [JSON.stringify(pxMerge_(row.save, pxClean_(d)))]); return 'ok'; }
function physLock(d) {   // hand in the multiple-choice part; from here on the camera may be used
  const me = pxMe_(d && d.sid, d && d.token);
  return exLocked_(() => { let row = pxFind_(me.sid); if (!row) throw new Error('ยังไม่ได้เริ่มสอบ'); if (row.st === 'mc') row = pxLockMc_(row, pxMerge_(row.save, pxClean_(d)), Math.min(Date.now(), pxEnd_(row))); return pxGive_(pxTick_(row, me), me); });
}
function pxDir_(name) {   // the folder is looked up once, then remembered
  const k = 'PX_DIR_' + name, id = pxProp_().getProperty(k); if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  return exLocked_(() => { const f = webDir_(name, webDir_(PX_DIR)); try { pxProp_().setProperty(k, f.getId()); } catch (e) {} return f; });
}
function physPhoto(d) {   // { sid, token, q: 1|2, k: id made by the page, d: base64 jpg } ; sending the same k twice adds nothing
  const me = pxMe_(d && d.sid, d && d.token), q = Number(d.q), k = String(d.k || '').replace(/\W/g, '').slice(0, 20); if ((q !== 1 && q !== 2) || !k) throw new Error('ข้อมูลไม่ครบ');
  const chk = () => { const r = pxFind_(me.sid); if (!r || r.st !== 'wr') throw new Error('CLOSED'); if (Date.now() > pxLast_(r) + 45000) throw new Error('CLOSED'); return r; }, list = (r) => ({ 1: r.pic[1].map((f) => f[0]), 2: r.pic[2].map((f) => f[0]) });
  let row = chk(); if (row.pic[q].some((f) => f[0] === k)) return list(row); if (row.pic[q].length >= PX.maxPic) throw new Error('ข้อนี้ครบ ' + PX.maxPic + ' รูปแล้ว');
  let b = null; try { b = Utilities.base64Decode(String(d.d)); } catch (e) {} const n = b ? b.length : 0;
  if (!(n > 2000 && n < 6e6 && (b[0] & 255) === 255 && (b[1] & 255) === 216 && (b[n - 2] & 255) === 255 && (b[n - 1] & 255) === 217)) throw new Error('รูปมาไม่ครบ');
  let id; try { const dir = pxDir_(me.cls.replace('/', '-')); id = dir.createFile(Utilities.newBlob(b, 'image/jpeg', (pxRoom_(me) || me.cls).replace('/', '-') + '_' + me.no + '_ข้อ' + q + '_' + (row.pic[q].length + 1) + '.jpg')).getId(); }
  catch (e) { throw new Error('ระบบรับรูปยังไม่พร้อม'); }
  return exLocked_(() => { row = chk(); if (!row.pic[q].some((f) => f[0] === k) && row.pic[q].length < PX.maxPic) { row.pic[q].push([k, id]); pxPut_(row, 10, [JSON.stringify(row.pic)]); } return list(row); });
}
function physUnphoto(d) {   // taken off the list; the file itself stays in the teacher's Drive
  const me = pxMe_(d && d.sid, d && d.token); return exLocked_(() => { const row = pxFind_(me.sid); if (!row || row.st !== 'wr') throw new Error('CLOSED'); [1, 2].forEach((q) => { row.pic[q] = row.pic[q].filter((f) => f[0] !== d.k); }); pxPut_(row, 10, [JSON.stringify(row.pic)]); return { 1: row.pic[1].map((f) => f[0]), 2: row.pic[2].map((f) => f[0]) }; });
}
function physEnd(d) { const me = pxMe_(d && d.sid, d && d.token); return exLocked_(() => { let row = pxFind_(me.sid); if (!row) throw new Error('ยังไม่ได้เริ่มสอบ'); if (row.st === 'wr') { pxPut_(row, 6, ['done', row.tM, Date.now()]); row = pxFind_(me.sid); pxOut_(row, me); } return { st: row.st }; }); }

/* ---------- แบบทบทวนใน Classroom ---------- */
const pxDay_ = (ms) => Utilities.formatDate(new Date(ms), 'Asia/Bangkok', 'yyyy-MM-dd'), pxEod_ = (ymd) => +new Date(ymd + 'T23:59:59+07:00');
const pxYmd_ = (v) => { if (v instanceof Date) { const p = pxDay_(+v), y = Number(p.slice(0, 4)); return (y > 2400 ? y - 543 : y) + p.slice(4); } const d = cgDueOf_(String(v || '').trim()); return d ? pxDay_(+d) : ''; }, pxShort_ = (ms) => { const p = pxDay_(ms).split('-').map(Number); return p[2] + '/' + p[1]; };
function pxWorks_() {   // tab "งานฟิสิกส์"
  return scVals_(PX_WK).slice(1).filter((r) => r[0] && r[1]).map((r) => ({ room: (scRoom_(r[0])[0] || ''), name: String(r[1]), full: Number(r[2]) || 10, post: Number(r[3]) || 0, cls: Number(r[4]) || 0, own: r[5], use: String(r[6]).trim() !== 'ไม่นับ' }));
}
const pxCut_ = (w, days) => pxYmd_(w.own) ? pxEod_(pxYmd_(w.own)) : w.cls || pxEod_(pxDay_(w.post + days * 864e5));   // the teacher's own date, then the date set in Classroom, then so many days after it was posted
function pxSubs_() { const by = {}; scVals_(PX_SUB).slice(1).forEach((r) => { by[String(r[3]).trim() + '|' + cgTitle_(r[4])] = { k: String(r[5]), at: Number(r[7]) || 0, g: r[8] === '' || r[8] == null ? null : Number(r[8]) }; }); return by; }
function pxOne_(w, s, days) {   // one work of one student: r = 0..1, null while there is still time
  const cut = pxCut_(w, days), o = { name: w.name, due: pxShort_(cut), r: null, t: 'ยังไม่มีข้อมูล' }; if (!s) return o;
  if (s.g != null) { o.r = s.g; o.t = 'ครูตรวจแล้ว'; return o; }
  if (s.at) { o.late = s.at > cut; o.r = o.late ? PX.late : 1; o.t = o.late ? 'ส่งช้า' : 'ส่งทัน'; return o; }
  o.k = s.k; o.t = CG_W[s.k] || s.k; if (s.k !== 'none') o.r = Date.now() > cut ? 0 : null; return o;
}
function physPull(key) {
  exKey_(key); if (typeof Classroom === 'undefined') throw new Error('ยังไม่ได้เพิ่มบริการ Google Classroom API');
  const lock = LockService.getDocumentLock(); lock.waitLock(60000); try { return pxPull_(); } finally { lock.releaseLock(); }
}
function pxPull_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), people = getRoster_().map((p) => Object.assign({ room: pxRoom_(p) }, p)).filter((p) => p.room && p.sid), mailTo = {}, note = [], lines = [], works = [], subs = [], old = pxWorks_(), was = scVals_(PX_SUB).slice(1);
  const tab = cgMailTab_(ss); if (tab) tab.getDataRange().getValues().slice(1).forEach((r) => cgMails_(r[4]).forEach((m) => { mailTo[m] = String(r[2]).trim(); }));
  scVals_(CG_FIX).slice(1).forEach((r) => { const sid = String(r[4] || '').trim(); if (sid) cgMails_(r[2]).forEach((m) => { mailTo[m] = sid; }); });
  const courses = cgAll_((t) => Classroom.Courses.list({ teacherId: 'me', courseStates: ['ACTIVE'], pageToken: t }), 'courses');
  PX.rooms.forEach((room) => {
    try {
      const c = cgCourse_(courses, room); if (!c) throw new Error('หาห้องใน Classroom ไม่เจอ'); const P = people.filter((p) => p.room === room);
      const acc = cgAll_((t) => Classroom.Courses.Students.list(c.id, { pageToken: t }), 'students').map((s) => { const f = s.profile || {}; return { id: s.userId, name: (f.name || {}).fullName || '', mail: String(f.emailAddress || '').toLowerCase() }; });
      const M = cgMatch_(P, acc, mailTo), has = {}; Object.keys(M.of).forEach((id) => { has[M.of[id]] = 1; });
      const cw = cgAll_((t) => Classroom.Courses.CourseWork.list(c.id, { pageToken: t }), 'courseWork').filter((x) => !x.state || x.state === 'PUBLISHED'), an = cw.filter((x) => cgTitle_(x.title) === cgTitle_(PX_ANCHOR))[0], topic = an && an.topicId;
      const mine = cw.filter((x) => topic ? x.topicId === topic : /ทบทวน/.test(x.title)).sort((a, b) => new Date(a.creationTime) - new Date(b.creationTime)); if (!mine.length) throw new Error('ไม่พบงานฟิสิกส์'); const rWorks = [], rSubs = [];
      mine.forEach((x) => {
        const d = x.dueDate, t = x.dueTime || {}, due = d ? (x.dueTime ? Date.UTC(d.year, d.month - 1, d.day, t.hours || 0, t.minutes || 0, 59) : pxEod_(d.year + '-' + ('0' + d.month).slice(-2) + '-' + ('0' + d.day).slice(-2))) : 0;
        const known = PX_POSTED[room + '|' + x.title.trim()], prev = old.filter((w) => w.room === room && cgTitle_(w.name) === cgTitle_(x.title))[0], post = known ? +new Date(known + 'T12:00:00+07:00') : +new Date(x.scheduledTime || x.creationTime);
        rWorks.push([room, x.title.trim(), x.maxPoints || '', post, due || '', prev ? prev.own : '', prev && !prev.use ? 'ไม่นับ' : 'นับ']);
        const by = {}; cgAll_((t2) => Classroom.Courses.CourseWork.StudentSubmissions.list(c.id, x.id, { pageToken: t2 }), 'studentSubmissions').forEach((s) => { const sid = M.of[s.userId]; if (sid) (by[sid] = by[sid] || []).push(s); });
        P.forEach((p) => { const r = has[p.sid] ? cgCell_(by[p.sid] || [], x.maxPoints || 10, x.maxPoints || 10, new Date(8e15)) : { k: 'none' }; rSubs.push([room, p.no, p.name, p.sid, x.title.trim(), r.k, r.at ? Utilities.formatDate(new Date(r.at), 'Asia/Bangkok', 'd/M HH:mm') : r.k === 'g' ? 'ครูตรวจแล้ว' : CG_W[r.k] || '', r.at || '', r.k === 'g' ? Math.min(1, Math.round(r.v / (x.maxPoints || 10) * 1000) / 1000) : '']); });
      });
      works.push.apply(works, rWorks); subs.push.apply(subs, rSubs);
    } catch (e) { note.push('⚠️ ' + room + ': ' + e.message + ' (ใช้ข้อมูลเดิมของห้องนี้)'); scVals_(PX_WK).slice(1).filter((r) => scRoom_(r[0])[0] === room).forEach((r) => works.push(r)); was.filter((r) => scRoom_(r[0])[0] === room).forEach((r) => subs.push(r)); }
  });
  const write = (name, head, rows) => { const sh = ss.getSheetByName(name) || ss.insertSheet(name); rows = [head].concat(rows.map((r) => ['ม.' + scRoom_(r[0])[0]].concat(r.slice(1, head.length)))); sh.clearContents(); sh.getRange(1, 1, rows.length, head.length).setValues(rows); sh.setFrozenRows(1); };
  write(PX_WK, ['ห้อง', 'งาน', 'คะแนนเต็ม', 'โพสต์ (ระบบใช้)', 'กำหนดใน Classroom (ระบบใช้)', 'กำหนดส่งที่ครูตั้งเอง (เช่น 25/12/2569)', 'นับ / ไม่นับ'], works);
  write(PX_SUB, ['ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'งาน', 'สถานะ (ระบบใช้)', 'ส่งเมื่อ', 'เวลา (ระบบใช้)', 'สัดส่วนคะแนนที่ครูให้'], subs);
  pxProp_().setProperty('PX_AT', String(Date.now()));
  return { title: 'ดึงแบบทบทวนฟิสิกส์แล้ว ' + works.length + ' งาน', text: note.join('\n') };
}

/* ---------- ผลการเรียน ---------- */
function pxTab_() {   // tab where the teacher types the notebook score
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_SC);
  if (!sh) { sh = ss.insertSheet(PX_SC); sh.getRange(1, 1, 1, 5).setValues([['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล', 'รหัสนักเรียน', 'ตรวจชีต (เต็ม ' + PX_MAX.sheet + ')']]); sh.getRange('D:D').setNumberFormat('@'); sh.setFrozenRows(1); }
  const has = {}; sh.getDataRange().getValues().slice(1).forEach((r) => { has[String(r[3]).trim()] = 1; });
  const add = getRoster_().filter((p) => p.sid && !has[p.sid] && (pxRoom_(p) || p.cls === TEST_CLASS)).map((p) => [p.cls, p.no, p.name, p.sid]); if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
}
function pxTyped_(bad) { const by = {}; scVals_(PX_SC).slice(1).forEach((r) => { const t = scTxt_(r[4]), n = Number(t); if (t === '') return; if (r[4] instanceof Date || !isFinite(n) || n < 0 || n > PX_MAX.sheet) { if (bad) bad.push(r[0] + ' เลขที่ ' + r[1] + ' · ตรวจชีต "' + t + '" ต้องเป็น 0–' + PX_MAX.sheet); return; } by[String(r[3]).trim()] = n; }); return by; }
function pxSum_(me, row, D) {   // D = { works, subs, typed, days }
  const room = pxRoom_(me) || (row && row.set), W = D.works.filter((w) => w.room === room && w.use).map((w) => pxOne_(w, D.subs[me.sid + '|' + cgTitle_(w.name)], D.days)), did = W.filter((w) => w.r != null), o = { max: PX_MAX, works: W, crDid: did.length };
  o.rev = did.length ? sc1_(did.reduce((a, w) => a + w.r, 0) / did.length * PX_MAX.rev) : null; o.sheet = D.typed[me.sid] == null ? null : D.typed[me.sid];
  const s = row && row.st === 'done' ? pxScore_(row, me) : null; o.mid = s ? s.total : null; o.part = s; return pxTot_(o);
}
function pxTot_(o) { const ks = ['rev', 'sheet', 'mid'].filter((k) => o[k] != null); o.total = Math.round(ks.reduce((a, k) => a + o[k], 0) * 10) / 10; o.outOf = ks.reduce((a, k) => a + PX_MAX[k], 0); o.wait = 3 - ks.length; return o; }
function physInfo(sid, token) {   // the physics boxes on the student's home page; null = this room does not take physics
  const me = exMe_(sid, token), test = me.cls === TEST_CLASS; if (!pxRoom_(me) && !test) return null;
  let row = pxFind_(me.sid); if (row && pxDue_(row)) row = exLocked_(() => pxTick_(pxFind_(me.sid), me));
  const S = pxSet_(), o = { test: test, sets: test ? PX.rooms : null, open: test || S.open.indexOf(pxRoom_(me)) >= 0, st: row ? row.st : 'none', min: PX.min }, works = pxWorks_();
  if (works.length || row || S.show) {
    const s = pxSum_(me, row, { works: works, subs: pxSubs_(), typed: pxTyped_(), days: S.days }); s.show = S.show; s.days = S.days; const at = Number(pxProp_().getProperty('PX_AT')); if (at) s.at = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm');
    if (!S.show) { s.rev = s.sheet = s.mid = s.part = null; s.works.forEach((w) => { w.r = null; if (!w.k) { w.t = /^(ส่ง|ครู)/.test(w.t) ? 'ส่งแล้ว ✓' : ''; delete w.late; } }); pxTot_(s); }
    o.score = s;
  }
  return o;
}

/* ---------- ครู ---------- */
function physAdmin(key) {
  exKey_(key); exLocked_(pxTab_); const S = pxSet_(), bad = [], D = { works: pxWorks_(), subs: pxSubs_(), typed: pxTyped_(bad), days: S.days }, by = {}, roster = getRoster_().filter((p) => pxRoom_(p) || p.cls === TEST_CLASS);
  let rows = pxSheet_().getDataRange().getValues().slice(1).map((r, i) => pxObj_(r, i + 2)); const who = {}; roster.forEach((p) => { who[p.sid] = p; });
  if (rows.some((r) => who[r.sid] && pxDue_(r))) { exLocked_(() => rows.filter((r) => who[r.sid] && pxDue_(r)).forEach((r) => pxTick_(pxFind_(r.sid), who[r.sid]))); rows = pxSheet_().getDataRange().getValues().slice(1).map((r, i) => pxObj_(r, i + 2)); }
  rows.forEach((r) => { by[r.sid] = r; });
  const people = roster.map((p) => {
    const r = by[p.sid], s = pxSum_(p, r, D), o = { cls: p.cls, room: pxRoom_(p), no: p.no, name: p.name, sid: p.sid, st: r ? r.st : 'none', rev: s.rev, sheet: s.sheet, mid: s.mid, total: s.total, outOf: s.outOf, works: s.works.map((w) => [w.name, w.t, w.r]) }; if (!r) return o;
    const x = pxScore_(r, p); return Object.assign(o, { set: r.set, mc: x.mc, w: x.w, pics: [r.pic[1].length, r.pic[2].length], leaves: r.save.leaves || 0, idle: r.save.idle || 0, auto: r.save.auto || 0, done: Object.keys(r.save.ans).filter((k) => r.save.ans[k] >= 0).length, blank: r.res ? r.res.blank : null, t: r.res ? Object.keys(r.res.q).map(Number).sort((a, b) => a - b).map((n) => r.res.q[n][2]) : null, ok: r.res ? Object.keys(r.res.q).map(Number).sort((a, b) => a - b).map((n) => r.res.q[n][0]) : null, min: r.tE ? Math.round((r.tE - r.t0) / 60000) : null });
  });
  const works = D.works.map((w) => { const c = { room: w.room, name: w.name, use: w.use, fix: !!pxYmd_(w.own) || !!w.cls, due: pxShort_(pxCut_(w, S.days)), sent: 0, no: 0, l7: 0, l14: 0, g: 0 }, c7 = pxCut_(w, 7), c14 = pxCut_(w, 14); roster.filter((p) => pxRoom_(p) === w.room).forEach((p) => { const s = D.subs[p.sid + '|' + cgTitle_(w.name)]; if (!s) return; if (s.g != null) { c.g++; return; } if (!s.at) { c.no++; return; } c.sent++; if (s.at > c7) c.l7++; if (s.at > c14) c.l14++; }); return c; });
  const at = Number(pxProp_().getProperty('PX_AT'));
  return { open: S.open, show: S.show, days: S.days, rooms: PX.rooms, max: PX_MAX, people: people, works: works, bad: bad.slice(0, 20), badN: bad.length, url: SpreadsheetApp.getActiveSpreadsheet().getUrl(), at: at ? Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm') : '' };
}
function physSet(key, s) { exKey_(key); const p = pxProp_(); if (s && Array.isArray(s.open)) p.setProperty('PX_OPEN', JSON.stringify(s.open.filter((r) => PX.rooms.indexOf(r) >= 0))); if (s && 'show' in s) p.setProperty('PX_SHOW', s.show ? '1' : '0'); if (s && (s.days === 7 || s.days === 14)) p.setProperty('PX_DAYS', String(s.days)); return pxSet_(); }
function pxWho_(sid) { const p = webMe_(sid), row = pxFind_(sid); if (!row) throw new Error('คนนี้ยังไม่ได้สอบ'); return { p: p, row: row }; }
function physView(key, sid) {   // everything needed to mark one student
  exKey_(key); const x = pxWho_(sid), row = x.row, W = PX_WRITTEN[row.set], S = PX_BANK[row.set];
  return { sid: x.p.sid, name: x.p.name, cls: x.p.cls, no: x.p.no, set: row.set, st: row.st, mark: row.mark, w: W.map((w, i) => { const v = w.v[pxVar_(x.p)]; return { title: w.title, t: v.t, f: w.f ? PX_FIG[w.f] : null, p: v.p, pics: row.pic[i + 1].map((f) => { try { return Utilities.base64Encode(DriveApp.getFileById(f[1]).getBlob().getBytes()); } catch (e) { return null; } }) }; }),
    mc: row.res ? S.map((q, n) => ({ t: q.t, r: q.r, ok: row.res.q[n][0], a: row.res.q[n][1] < 0 ? '' : q.o[row.res.q[n][1]], k: q.o[0] })) : [] };
}
function physMark(key, sid, q, pts) {
  exKey_(key); return exLocked_(() => { const x = pxWho_(sid), P = PX_WRITTEN[x.row.set][q - 1].v[pxVar_(x.p)].p; x.row.mark[q] = P.map((p, k) => { const v = pts && pts[k]; if (v == null || v === '') return null; const n = Number(v); if (!(n >= 0 && n <= p[1])) throw new Error('คะแนนเกินเต็ม'); return Math.round(n * 2) / 2; }); pxPut_(x.row, 11, [JSON.stringify(x.row.mark)]); pxOut_(x.row, x.p); const s = pxScore_(x.row, x.p); return { mark: x.row.mark, w: s.w, total: s.total }; });
}
function physReset(key, sid) {   // a fresh attempt; the old row stays in the hidden tab
  exKey_(key); return exLocked_(() => { const row = pxFind_(sid); if (!row) return 'none'; pxPut_(row, 1, [String(sid) + ' (ยกเลิก ' + Date.now() + ')']); const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PX_TAB); if (sh) { const v = sh.getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][3]) === String(sid)) sh.deleteRow(i + 1); } return 'ok'; });
}

/* ประตูรับคำสั่งจากหน้าเว็บ ชุดล่าสุด (ไฟล์นี้ต้องอยู่ล่างสุด) */
function doPost(e) {
  const F = { checkId, setPassword, login, myProgress, saveResult, lessonCtx, getDashboard, resetPassword, resetTestUsers,
    examInfo, examStart, examSave, examSubmit, examAdmin, examSet, examReset, examDemo, homeInfo, scoreAdmin, scoreSet, scorePull, workSend, scoreWeb, scoreView, scoreRedo,
    physInfo, physStart, physSave, physLock, physPhoto, physUnphoto, physEnd, physAdmin, physSet, physPull, physView, physMark, physReset };
  let out;
  try { const q = JSON.parse(e.postData.contents); if (!F[q.fn]) throw new Error('unknown'); out = { ok: true, data: F[q.fn].apply(null, q.args || []) }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
