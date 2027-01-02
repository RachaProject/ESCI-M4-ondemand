/* ===== ฟิสิกส์ ม.4/1 4/6 4/7 · สอบกลางภาค + ผลการเรียน =====
   ตอนส่งครูต่อรวมกับ PhysicsBank, Earth5Bank, Earth5 เป็นไฟล์เดียวชื่อ Exams วางล่างสุดใต้ ClassroomScore
   คะแนนถึงกลางภาค 45 = แบบทบทวนใน Classroom 15 + ตรวจชีต 10 + สอบกลางภาค 20 (ปรนัย 10 + ข้อเขียน 10)
   แท็บที่ระบบสร้าง: "คะแนนฟิสิกส์" ครูพิมพ์คะแนนตรวจชีต · "งานฟิสิกส์" รายชื่องานและกำหนดส่ง · "ส่งงานฟิสิกส์" ใครส่งเมื่อไร · "สอบฟิสิกส์" ผลสอบ · แท็บซ่อน "ฟิสิกส์รายคน" ห้ามแก้มือ
   ตัวข้อสอบอยู่ใน PhysicsBank.gs ห้ามขึ้น GitHub */
const PX = { rooms: ['4/1', '4/6', '4/7'], min: 90, netMin: 10, per: 0.5, late: 0.7 }, PX_MAX = { rev: 15, sheet: 10, mid: 20 };
const PX_HID = 'ฟิสิกส์รายคน', PX_TAB = 'สอบฟิสิกส์', PX_SC = 'คะแนนฟิสิกส์', PX_WK = 'งานฟิสิกส์', PX_SUB = 'ส่งงานฟิสิกส์', PX_DIR = 'สอบกลางภาค ฟิสิกส์ ม.4';
const PX_ANCHOR = 'แบบฝึกทบทวน - งาน';   // งานนี้มีทุกห้อง: งานอื่นที่อยู่หัวข้อเดียวกันใน Classroom คืองานฟิสิกส์
const PX_POSTED = { '4/1|ทบทวนกฎการอนุรักษ์พลังงาน': '2026-12-11', '4/6|แบบฝึกทบทวน - งาน': '2026-11-13', '4/6|แบบฝึกหัดทบทวน_พลังงานศักย์สปริง': '2026-12-11', '4/6|แบบฝึกหัดทบทวน งานและกำลัง': '2026-11-21',
  '4/7|แบบฝึกทบทวน - งาน': '2026-11-13', '4/7|ทบทวนเรื่องงาน': '2026-11-21', '4/7|แบบฝึกหัดทบทวน_งานกำลังพลังงานจลน์': '2026-12-11', '4/7|ทบทวนพลังงานศักย์โน้มถ่วง': '2026-12-18' };   // วันที่โพสต์จริงตามหน้า Classroom (API ให้แค่วันสร้างร่าง)
const pxProp_ = () => PropertiesService.getScriptProperties();
const pxRoom_ = (me) => { const r = scRoom_(me.cls)[0]; return PX.rooms.indexOf(r) >= 0 ? r : null; };
function pxSet_() { const p = pxProp_(); let open = []; try { open = JSON.parse(p.getProperty('PX_OPEN') || '[]'); } catch (e) {} return { open: open, show: p.getProperty('PX_SHOW') === '1', days: Number(p.getProperty('PX_DAYS')) || 7 }; }
function pxMe_(sid, token) { const me = exMe_(sid, token); if (!pxRoom_(me) && me.cls !== TEST_CLASS) throw new Error('ห้องนี้ไม่ได้เรียนฟิสิกส์'); return me; }

/* ---------- แถวของแต่ละคน ---------- */
const PX_COL = ['รหัสนักเรียน', 'ชุด', 'เริ่ม', 'ลำดับข้อ', 'คำตอบ', 'สถานะ', '(ไม่ใช้)', 'จบ', 'ผลปรนัย', 'ลายมือ', 'คะแนนข้อเขียน'];
function pxSheet_() { const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_HID); if (!sh) { sh = ss.insertSheet(PX_HID); sh.appendRow(PX_COL); sh.getRange('A:B').setNumberFormat('@'); sh.hideSheet(); } return sh; }
const pxObj_ = (r, i) => { const j = (x, d) => x ? JSON.parse(x) : d; return { i: i, sid: String(r[0]), set: scRoom_(r[1])[0] || '', t0: Number(r[2]), paper: j(r[3], null), save: j(r[4], { ans: {}, t: {}, leaves: 0 }), st: String(r[5]), tE: Number(r[7]) || 0, res: j(r[8], null), ink: j(r[9], {}), mark: j(r[10], {}) }; };
function pxFind_(sid) { const v = pxSheet_().getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(sid)) return pxObj_(v[i], i + 1); return null; }
const pxPut_ = (row, col, val) => pxSheet_().getRange(row.i, col, 1, val.length).setValues([val]);
const pxEnd_ = (row) => row.t0 + PX.min * 60000, pxDue_ = (row) => row.st === 'mc' && Date.now() > pxEnd_(row) + PX.netMin * 60000;   // the page hands in by itself when the time is up; the extra minutes are only for a lost connection

function pxClean_(d) {   // only the numbers the page is allowed to send
  const n = (v, b) => { v = Math.round(Number(v)); return isFinite(v) ? Math.max(0, Math.min(b, v)) : 0; }, o = { ans: {}, t: {}, leaves: n(d && d.leaves, 99), idle: n(d && d.idle, 99), auto: d && d.auto ? 1 : 0, rev: n(d && d.rev, 1e6) };
  for (let k = 0; k < 20; k++) { const a = d && d.ans && d.ans[k]; if (a != null) o.ans[k] = a === -1 ? -1 : n(a, 4); if (d && d.t && d.t[k]) o.t[k] = n(d.t[k], 5400); }
  return o;
}
function pxMerge_(a, b) { const nw = (b.rev || 0) >= (a.rev || 0); return { ans: nw ? Object.assign({}, a.ans, b.ans) : Object.assign({}, b.ans, a.ans), t: nw ? Object.assign({}, a.t, b.t) : a.t, leaves: Math.max(a.leaves || 0, b.leaves), idle: Math.max(a.idle || 0, b.idle || 0), auto: a.auto || b.auto ? 1 : 0, rev: Math.max(a.rev || 0, b.rev || 0) }; }   // a late message never replaces a newer answer
function pxGrade_(row, save) { let ok = 0, blank = 0; const q = {}; row.paper.o.forEach((n, k) => { const a = save.ans[k], hit = a != null && a >= 0 && row.paper.p[k][a] === 0; if (a == null || a < 0) blank++; if (hit) ok++; q[n] = [hit ? 1 : 0, a == null || a < 0 ? -1 : row.paper.p[k][a], save.t[k] || 0]; }); return { ok: ok, mc: ok * PX.per, blank: blank, q: q }; }
function pxFinish_(row, me, save, at) { pxPut_(row, 5, [JSON.stringify(save), 'done', '', at, JSON.stringify(pxGrade_(row, save))]); row = pxFind_(row.sid); pxOut_(row, me); return row; }
const pxTick_ = (row, me) => pxDue_(row) ? pxFinish_(row, me, row.save, pxEnd_(row)) : row;   // inside the lock
const pxVar_ = (me) => Number(me.no) % 2 === 1 ? 0 : 1;
function pxScore_(row, me) {   // written scores stay null until every sub-part has been marked
  const w = PX_WRITTEN[row.set], out = { mc: row.res ? row.res.mc : null, w: [null, null], total: null };
  w.forEach((x, i) => { const P = x.v[pxVar_(me)].p, m = row.mark[i + 1] || []; if (P.every((p, k) => m[k] != null)) out.w[i] = P.reduce((a, p, k) => a + m[k], 0); });
  if (out.mc != null && out.w[0] != null && out.w[1] != null) out.total = Math.round((out.mc + out.w[0] + out.w[1]) * 10) / 10;
  return out;
}
function pxOut_(row, me) {   // the teacher's readable tab, one line per student
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_TAB);
  if (!sh) { sh = ss.insertSheet(PX_TAB); sh.appendRow(['ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'ชุด', 'ปรนัย (10)', 'ข้อเขียน 1 (5)', 'ข้อเขียน 2 (5)', 'รวม (20)', 'ออกจากหน้า', 'ส่งอัตโนมัติ', 'ไม่ตอบ (ข้อ)', 'ใช้เวลา (นาที)', 'ลายมือข้อ 1', 'ลายมือข้อ 2']); sh.getRange('D:D').setNumberFormat('@'); sh.setFrozenRows(1); }
  const s = pxScore_(row, me), b = (x) => x == null ? '' : x, url = (f) => f ? 'https://drive.google.com/file/d/' + f.id + '/view' : '';
  const line = [me.cls, me.no, me.name, me.sid, row.set === '4/0' ? 'สอบแก้ ชุดใหม่' : 'ม.' + row.set, b(s.mc), b(s.w[0]), b(s.w[1]), b(s.total), row.save.leaves || 0, row.save.auto ? 'ใช่' : '', row.res ? row.res.blank : '', Math.round(((row.tE || Date.now()) - row.t0) / 6000) / 10, url(row.ink[1]), url(row.ink[2])];
  const v = sh.getDataRange().getValues(); let at = 0; for (let i = 1; i < v.length; i++) if (String(v[i][3]) === me.sid) at = i + 1;
  if (at) sh.getRange(at, 1, 1, line.length).setValues([line]); else sh.appendRow(line); if (me.rt) rtPut_('phys', me, { k: me.rt, v: s.total });
}

/* ---------- นักเรียน: สอบ ---------- */
function pxGive_(row, me) {   // the paper without answers
  const S = PX_BANK[row.set], W = PX_WRITTEN[row.set], fig = {}, use = (f) => { if (f) fig[f] = PX_FIG[f]; return f || null; }, now = Date.now(), o = { id: row.t0, st: row.st, set: row.set, left: pxEnd_(row) - now, save: row.save, ink: {} };
  if (row.st === 'done') return o;
  [1, 2].forEach((q) => { const f = row.ink[q]; if (f) try { const t = DriveApp.getFileById(f.id).getBlob().getDataAsString(); o.ink[q] = { rev: f.rev, w: f.w, s: (t.match(/points="[^"]*"/g) || []).map((m) => m.slice(8, -1).split(/[ ,]/).map(Number)) }; } catch (e) {} });   // the writing comes back on another device
  o.q = row.paper.o.map((n, k) => ({ t: S[n].t, f: use(S[n].f), o: row.paper.p[k].map((i) => S[n].o[i]) }));
  o.w = W.map((w) => { const v = w.v[pxVar_(me)]; return { f: use(w.f), t: v.t, p: v.p.map((p) => [p[0], p[1]]) }; });
  o.fig = fig; return o;
}
function physStart(sid, token, set) {   // the same paper comes back after a reload or on another device, and the clock keeps running
  const me = pxMe_(sid, token), test = me.cls === TEST_CLASS;
  const old = pxFind_(me.sid); if (old) return pxGive_(pxDue_(old) ? exLocked_(() => pxTick_(pxFind_(me.sid), me)) : old, me);
  if (me.rt ? !rtCan_('phys', me) : !test && pxSet_().open.indexOf(pxRoom_(me)) < 0) throw new Error('CLOSED');
  const s = me.rt === 2 ? '4/0' : test ? String(set) : pxRoom_(me);   // round 1 of the retake = the same paper as the real exam if (!PX_BANK[s]) throw new Error('เลือกชุดข้อสอบก่อน');
  const seq = (n) => { const a = []; for (let i = 0; i < n; i++) a.push(i); return a; }, o = exMix_(seq(20)), paper = JSON.stringify({ o: o, p: o.map(() => exMix_(seq(5))) });
  exLocked_(() => { if (!pxFind_(me.sid)) pxSheet_().appendRow([me.sid, 'ม.' + s, Date.now(), paper, '', 'mc', '', '', '', '', '']); });   // the lock is held only for the write: a whole class starts at once
  return pxGive_(pxFind_(me.sid), me);
}
function physSave(d) { const me = pxMe_(d && d.sid, d && d.token), row = pxFind_(me.sid); if (!row || row.st !== 'mc') return 'closed'; pxPut_(row, 5, [JSON.stringify(pxMerge_(row.save, pxClean_(d)))]); return 'ok'; }
function physSubmit(d) {   // hand in everything; the writing has been sent before this
  const me = pxMe_(d && d.sid, d && d.token);
  return exLocked_(() => { const row = pxFind_(me.sid); if (!row) throw new Error('ยังไม่ได้เริ่มสอบ'); if (row.st === 'mc') pxFinish_(row, me, pxMerge_(row.save, pxClean_(d)), Date.now()); return { st: 'done' }; });
}
function pxDir_(name) {   // the folder is looked up once, then remembered
  const k = 'PX_DIR_' + name, id = pxProp_().getProperty(k); if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  return exLocked_(() => { const f = webDir_(name, webDir_(PX_DIR)); try { pxProp_().setProperty(k, f.getId()); } catch (e) {} return f; });
}
function pxDraw_(list, w) {   // strokes from a page -> a clean SVG; only numbers get through
  let total = 0, H = 200; const S = (Array.isArray(list) ? list : []).slice(0, 6000).map((a) => { const o = []; for (let i = 0; i + 1 < a.length && total < 400000; i += 2) { const x = Math.round(Number(a[i]) * 10) / 10, y = Math.round(Number(a[i + 1]) * 10) / 10; if (!isFinite(x) || !isFinite(y)) continue; o.push(x + ',' + y); total += 2; if (y > H) H = Math.min(8000, y); } return o.join(' '); }).filter(String);
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + w + ' ' + Math.round(H + 30) + '" width="' + w * 2 + '"><rect width="100%" height="100%" fill="#fff"/><g fill="none" stroke="#1d2a6b" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' + S.map((p) => '<polyline points="' + p + '"/>').join('') + '</g></svg>';
  return { S: S, svg: svg };
}
function physInk(d) {   // { q: 1|2, rev, w: paper width, s: [[x,y,x,y,...], ...] } -> one SVG file per question in the teacher's Drive, overwritten each time
  const me = pxMe_(d && d.sid, d && d.token), q = Number(d.q), rev = Math.round(Number(d.rev)) || 0, w = Math.max(200, Math.min(1000, Math.round(Number(d.w)) || 400)); if (q !== 1 && q !== 2) throw new Error('ข้อมูลไม่ครบ');
  const row = pxFind_(me.sid); if (!row || row.st !== 'mc') return 'closed'; const old = row.ink[q]; if (old && old.rev >= rev) return 'ok';
  const M = pxDraw_(d.s, w), S = M.S, svg = M.svg;
  let id = old && old.id; try { if (id) { try { DriveApp.getFileById(id).setContent(svg); } catch (e) { id = null; } } if (!id) id = pxDir_(me.cls.replace('/', '-')).createFile((pxRoom_(me) || me.cls).replace('/', '-') + '_' + me.no + '_ข้อ' + q + (me.rt ? '_สอบแก้' + me.rt : '') + '.svg', svg, 'image/svg+xml').getId(); }
  catch (e) { throw new Error('ระบบเก็บลายมือยังไม่พร้อม'); }
  return exLocked_(() => { const r = pxFind_(me.sid); if (!r || r.i !== row.i || r.st !== 'mc') return 'closed'; if (!r.ink[q] || r.ink[q].rev < rev) { r.ink[q] = { id: id, rev: rev, w: w, n: S.length }; pxPut_(r, 10, [JSON.stringify(r.ink)]); } return 'ok'; });
}

/* ---------- แบบทบทวนใน Classroom ---------- */
const pxDay_ = (ms) => Utilities.formatDate(new Date(ms), 'Asia/Bangkok', 'yyyy-MM-dd'), pxEod_ = (ymd) => +new Date(ymd + 'T23:59:59+07:00');
const pxYmd_ = (v) => { if (v instanceof Date) { const p = pxDay_(+v), y = Number(p.slice(0, 4)); return (y > 2400 ? y - 543 : y) + p.slice(4); } const d = cgDueOf_(String(v || '').trim()); return d ? pxDay_(+d) : ''; }, pxShort_ = (ms) => { const p = pxDay_(ms).split('-').map(Number); return p[2] + '/' + p[1]; };
const PX_Z = { rooms: PX.rooms, people: () => getRoster_(), wk: PX_WK, sub: PX_SUB, posted: PX_POSTED, at: 'PX_AT', grade: 'ม.', fix: null, pick: (cw) => { const an = cw.filter((x) => cgTitle_(x.title) === cgTitle_(PX_ANCHOR))[0], topic = an && an.topicId; return cw.filter((x) => topic ? x.topicId === topic : /ทบทวน/.test(x.title)); } };
function pxWorks_(Z) {   // tab "งานฟิสิกส์" (or the one of the subject in Z)
  return scVals_((Z || PX_Z).wk).slice(1).filter((r) => r[0] && r[1]).map((r) => ({ room: (scRoom_(r[0])[0] || ''), name: String(r[1]), full: Number(r[2]) || 10, post: Number(r[3]) || 0, cls: Number(r[4]) || 0, own: r[5], use: String(r[6]).trim() !== 'ไม่นับ' }));
}
const pxCut_ = (w, days) => pxYmd_(w.own) ? pxEod_(pxYmd_(w.own)) : w.cls || pxEod_(pxDay_(w.post + days * 864e5));   // the teacher's own date, then the date set in Classroom, then so many days after it was posted
function pxSubs_(Z) { const by = {}; scVals_((Z || PX_Z).sub).slice(1).forEach((r) => { by[String(r[3]).trim() + '|' + cgTitle_(r[4])] = { k: String(r[5]), at: Number(r[7]) || 0, g: r[8] === '' || r[8] == null ? null : Number(r[8]) }; }); return by; }
function pxOne_(w, s, days) {   // one work of one student: r = 0..1, null while there is still time
  const cut = pxCut_(w, days), o = { name: w.name, full: w.full, due: pxShort_(cut), r: null, t: 'ยังไม่มีข้อมูล' }; if (!s) return o;
  if (s.g != null) { o.r = s.g; o.t = 'ครูตรวจแล้ว'; return o; }
  if (s.at) { o.late = s.at > cut; o.r = o.late ? PX.late : 1; o.t = o.late ? 'ส่งช้า' : 'ส่งทัน'; return o; }
  o.k = s.k; o.t = CG_W[s.k] || s.k; if (s.k !== 'none') o.r = Date.now() > cut ? 0 : null; return o;
}
function physPull(key) {
  exKey_(key); if (typeof Classroom === 'undefined') throw new Error('ยังไม่ได้เพิ่มบริการ Google Classroom API');
  const lock = LockService.getDocumentLock(); lock.waitLock(60000); try { return amPull_(key, () => pxPull_(PX_Z)); } finally { lock.releaseLock(); }
}
function pxPull_(Z) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), people = Z.people().map((p) => Object.assign({ room: scRoom_(p.cls).filter((r) => Z.rooms.indexOf(r) >= 0)[0] }, p)).filter((p) => p.room && p.sid), mailTo = {}, note = [], lines = [], works = [], subs = [], old = pxWorks_(Z), was = scVals_(Z.sub).slice(1), left = [], fixed = [];
  const tab = cgMailTab_(ss); if (tab) tab.getDataRange().getValues().slice(1).forEach((r) => cgMails_(r[4]).forEach((m) => { mailTo[m] = String(r[2]).trim(); }));
  scVals_(CG_FIX).slice(1).concat(Z.fix ? scVals_(Z.fix).slice(1) : []).forEach((r) => { const sid = String(r[4] || '').trim(); if (sid) cgMails_(r[2]).forEach((m) => { mailTo[m] = sid; }); });
  if (Z.fix) scVals_(Z.fix).slice(1).forEach((r) => { if (String(r[4] || '').trim()) fixed.push(r.slice(0, 5)); });
  const courses = cgAll_((t) => Classroom.Courses.list({ teacherId: 'me', courseStates: ['ACTIVE'], pageToken: t }), 'courses');
  Z.rooms.forEach((room) => {
    try {
      const c = cgCourse_(courses, room); if (!c) throw new Error('หาห้องใน Classroom ไม่เจอ'); const P = people.filter((p) => p.room === room);
      const acc = cgAll_((t) => Classroom.Courses.Students.list(c.id, { pageToken: t }), 'students').map((s) => { const f = s.profile || {}; return { id: s.userId, name: (f.name || {}).fullName || '', mail: String(f.emailAddress || '').toLowerCase() }; });
      const M = cgMatch_(P, acc, mailTo), has = {}; Object.keys(M.of).forEach((id) => { has[M.of[id]] = 1; }); if (Z.fix) M.left.forEach((a) => left.push([room, a.name, a.mail, a.guess, '']));
      const cw = cgAll_((t) => Classroom.Courses.CourseWork.list(c.id, { pageToken: t }), 'courseWork').filter((x) => !x.state || x.state === 'PUBLISHED');
      const mine = Z.pick(cw).sort((a, b) => new Date(a.creationTime) - new Date(b.creationTime)); if (!mine.length) throw new Error('ไม่พบงานของวิชานี้'); const rWorks = [], rSubs = [];
      mine.forEach((x) => {
        const d = x.dueDate, t = x.dueTime || {}, due = d ? (x.dueTime ? Date.UTC(d.year, d.month - 1, d.day, t.hours || 0, t.minutes || 0, 59) : pxEod_(d.year + '-' + ('0' + d.month).slice(-2) + '-' + ('0' + d.day).slice(-2))) : 0;
        const known = Z.posted[room + '|' + x.title.trim()], prev = old.filter((w) => w.room === room && cgTitle_(w.name) === cgTitle_(x.title))[0], post = known ? +new Date(known + 'T12:00:00+07:00') : +new Date(x.scheduledTime || x.creationTime);
        rWorks.push([room, x.title.trim(), x.maxPoints || '', post, due || '', prev ? prev.own : '', prev && !prev.use ? 'ไม่นับ' : 'นับ']);
        const by = {}; cgAll_((t2) => Classroom.Courses.CourseWork.StudentSubmissions.list(c.id, x.id, { pageToken: t2 }), 'studentSubmissions').forEach((s) => { const sid = M.of[s.userId]; if (sid) (by[sid] = by[sid] || []).push(s); });
        P.forEach((p) => { const r = has[p.sid] ? cgCell_(by[p.sid] || [], x.maxPoints || 10, x.maxPoints || 10, new Date(8e15)) : { k: 'none' }; rSubs.push([room, p.no, p.name, p.sid, x.title.trim(), r.k, r.at ? Utilities.formatDate(new Date(r.at), 'Asia/Bangkok', 'd/M HH:mm') : r.k === 'g' ? 'ครูตรวจแล้ว' : CG_W[r.k] || '', r.at || '', r.k === 'g' ? Math.min(1, Math.round(r.v / (x.maxPoints || 10) * 1000) / 1000) : '']); });
      });
      works.push.apply(works, rWorks); subs.push.apply(subs, rSubs);
    } catch (e) { note.push('⚠️ ' + room + ': ' + e.message + ' (ใช้ข้อมูลเดิมของห้องนี้)'); scVals_(Z.wk).slice(1).filter((r) => scRoom_(r[0])[0] === room).forEach((r) => works.push(r)); was.filter((r) => scRoom_(r[0])[0] === room).forEach((r) => subs.push(r)); }
  });
  const write = (name, head, rows) => { const sh = ss.getSheetByName(name) || ss.insertSheet(name); rows = [head].concat(rows.map((r) => ['ม.' + scRoom_(r[0])[0]].concat(r.slice(1, head.length)))); sh.clearContents(); sh.getRange(1, 1, rows.length, head.length).setValues(rows); sh.setFrozenRows(1); };
  write(Z.wk, ['ห้อง', 'งาน', 'คะแนนเต็ม', 'โพสต์ (ระบบใช้)', 'กำหนดใน Classroom (ระบบใช้)', 'กำหนดส่งที่ครูตั้งเอง (เช่น 25/12/2569)', 'นับ / ไม่นับ'], works);
  write(Z.sub, ['ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'งาน', 'สถานะ (ระบบใช้)', 'ส่งเมื่อ', 'เวลา (ระบบใช้)', 'สัดส่วนคะแนนที่ครูให้'], subs);
  if (Z.fix && (left.length || fixed.length)) { const sh = ss.getSheetByName(Z.fix) || ss.insertSheet(Z.fix), rows = [['ห้อง', 'ชื่อใน Classroom', 'อีเมล', 'น่าจะเป็น', 'รหัสนักเรียน (ครูใส่ช่องนี้)']].concat(left.map((x) => ['ม.' + x[0]].concat(x.slice(1))), fixed); sh.clearContents(); sh.getRange(1, 1, rows.length, 5).setValues(rows); sh.setFrozenRows(1); if (left.length) note.push('⚠️ จับคู่ไม่ได้ ' + left.length + ' บัญชี ดูแท็บ "' + Z.fix + '" ใส่รหัสนักเรียนแล้วดึงใหม่ (ครูหรือคนที่ย้ายออกแล้ว เว้นว่างได้)'); }
  const none = {}; subs.forEach((r) => { if (r[5] === 'none') none[r[3]] = 'ม.' + scRoom_(r[0])[0] + ' เลขที่ ' + r[1]; }); const nn = Object.keys(none).map((k) => none[k]); if (nn.length) note.push('⚠️ ยังไม่พบบัญชีใน Classroom ' + nn.length + ' คน: ' + nn.slice(0, 15).join(', '));
  pxProp_().setProperty(Z.at, String(Date.now()));
  return { title: 'ดึงงานจาก Classroom แล้ว ' + works.length + ' รายการ', text: note.join('\n') };
}

function pxStat_(D, roster) {   // one line per Classroom work for the teacher page
  return D.works.map((w) => { const c = { room: w.room, name: w.name, use: w.use, fix: !!pxYmd_(w.own) || !!w.cls, due: pxShort_(pxCut_(w, D.days)), sent: 0, no: 0, l7: 0, l14: 0, g: 0 }, c7 = pxCut_(w, 7), c14 = pxCut_(w, 14); roster.filter((p) => scRoom_(p.cls)[0] === w.room).forEach((p) => { const s = D.subs[p.sid + '|' + cgTitle_(w.name)]; if (!s) return; if (s.g != null) { c.g++; return; } if (!s.at) { c.no++; return; } c.sent++; if (s.at > c7) c.l7++; if (s.at > c14) c.l14++; }); return c; });
}
function pxUse_(Z, room, name, use) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(Z.wk); let n = 0; if (sh) sh.getDataRange().getValues().forEach((r, i) => { if (i && scRoom_(r[0])[0] === room && cgTitle_(r[1]) === cgTitle_(name)) { sh.getRange(i + 1, 7, 1, 1).setValues([[use ? 'นับ' : 'ไม่นับ']]); n++; } }); return n; }
/* ---------- ผลการเรียน ---------- */
function pxTab_() {   // tab where the teacher types the notebook score
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(PX_SC);
  if (!sh) { sh = ss.insertSheet(PX_SC); sh.getRange(1, 1, 1, 5).setValues([['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล', 'รหัสนักเรียน', 'ตรวจชีต (เต็ม ' + PX_MAX.sheet + ')']]); sh.getRange('D:D').setNumberFormat('@'); sh.setFrozenRows(1); }
  const has = {}; sh.getDataRange().getValues().slice(1).forEach((r) => { has[String(r[3]).trim()] = 1; });
  const add = getRoster_().filter((p) => p.sid && !has[p.sid] && (pxRoom_(p) || p.cls === TEST_CLASS)).map((p) => [p.cls, p.no, p.name, p.sid]); if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
}
function pxTyped_(bad) { const by = {}; scVals_(PX_SC).slice(1).forEach((r) => { const t = scTxt_(r[4]), n = Number(t); if (t === '') return; if (r[4] instanceof Date || !isFinite(n) || n < 0 || n > PX_MAX.sheet) { if (bad) bad.push(r[0] + ' เลขที่ ' + r[1] + ' · ตรวจชีต "' + t + '" ต้องเป็น 0–' + PX_MAX.sheet); return; } by[String(r[3]).trim()] = n; }); return by; }
function pxSum_(me, row, D) {   // D = { works, subs, typed, days, X: kpData_() }
  const room = pxRoom_(me) || (row && row.set), W = D.works.filter((w) => w.room === room && w.use).map((w) => kpFix_(D.X, 'phys', me.sid, Object.assign(pxOne_(w, D.subs[me.sid + '|' + cgTitle_(w.name)], D.days), { count: true }))).concat(kpWorks_(D.X, 'phys', me)), did = W.filter((w) => w.count && w.r != null), o = { max: PX_MAX, works: W, crDid: did.length };
  o.rev = did.length ? sc1_(did.reduce((a, w) => a + w.r, 0) / did.length * PX_MAX.rev) : null; o.sheet = D.typed[me.sid] == null ? null : D.typed[me.sid];
  const s = row && row.st === 'done' ? pxScore_(row, me) : null; o.mid = s ? s.total : null; o.part = s; rtMid_(D.X, 'phys', me.sid, o); kpParts_(D.X, 'phys', me.sid, o); return pxTot_(o);
}
function pxTot_(o) { return kpTotal_(o, PX_MAX, ['rev', 'sheet'], ['mid']); }
function physInfo(sid, token) {   // the physics boxes on the student's home page; null = this room does not take physics
  const me = exMe_(sid, token), test = me.cls === TEST_CLASS; if (!pxRoom_(me) && !test) return null;
  let row = pxFind_(me.sid); if (row && pxDue_(row)) row = exLocked_(() => pxTick_(pxFind_(me.sid), me));
  if (me.rt) return { test: test, sets: test && me.rt === 1 ? PX.rooms : null, open: rtCan_('phys', me), st: row ? row.st : 'none', min: PX.min };
  const S = pxSet_(), o = { test: test, sets: test ? PX.rooms : null, open: test || S.open.indexOf(pxRoom_(me)) >= 0, st: row ? row.st : 'none', min: PX.min }, works = pxWorks_();
  let real = null;
  if (works.length || row || S.show) {
    const s = pxSum_(me, row, { works: works, subs: pxSubs_(), typed: pxTyped_(), days: S.days, X: kpData_() }); real = s.ed.mid || s.mid0 == null ? s.mid : s.mid0; s.show = S.show; s.days = S.days; const at = Number(pxProp_().getProperty('PX_AT')); if (at) s.at = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm');
    if (!S.show) { s.rev = s.sheet = s.mid = s.part = null; delete s.mid0; delete s.rt; kpHide_(s); pxTot_(s); }
    o.score = s;
  }
  o.rt = rtInfo_('phys', me, real, S.show);
  return o;
}

/* ---------- ครู ---------- */
function physAdmin(key) {
  exKey_(key); exLocked_(pxTab_); const S = pxSet_(), bad = [], D = { works: pxWorks_(), subs: pxSubs_(), typed: pxTyped_(bad), days: S.days, X: kpData_() }, by = {}, roster = getRoster_().filter((p) => pxRoom_(p) || p.cls === TEST_CLASS);
  let rows = pxSheet_().getDataRange().getValues().slice(1).map((r, i) => pxObj_(r, i + 2)); const who = {}; roster.forEach((p) => { who[p.sid] = p; });
  if (rows.some((r) => who[r.sid] && pxDue_(r))) { exLocked_(() => rows.filter((r) => who[r.sid] && pxDue_(r)).forEach((r) => pxTick_(pxFind_(r.sid), who[r.sid]))); rows = pxSheet_().getDataRange().getValues().slice(1).map((r, i) => pxObj_(r, i + 2)); }
  rows.forEach((r) => { by[r.sid] = r; });
  const people = roster.map((p) => {
    const r = by[p.sid], s = pxSum_(p, r, D), o = { cls: p.cls, room: pxRoom_(p), no: p.no, name: p.name, sid: p.sid, st: r ? r.st : 'none', rev: s.rev, sheet: s.sheet, mid: s.mid, mid0: s.mid0, total: s.total, outOf: s.outOf, bonus: s.bonus, ed: s.ed, works: s.works.map(kpCell_) }; if (!r) return o;
    const x = pxScore_(r, p); return Object.assign(o, { set: r.set, mc: x.mc, w: x.w, ink: [1, 2].map((q) => r.ink[q] ? r.ink[q].n : 0), leaves: r.save.leaves || 0, idle: r.save.idle || 0, auto: r.save.auto || 0, done: Object.keys(r.save.ans).filter((k) => r.save.ans[k] >= 0).length, blank: r.res ? r.res.blank : null, t: r.res ? Object.keys(r.res.q).map(Number).sort((a, b) => a - b).map((n) => r.res.q[n][2]) : null, ok: r.res ? Object.keys(r.res.q).map(Number).sort((a, b) => a - b).map((n) => r.res.q[n][0]) : null, min: r.tE ? Math.round((r.tE - r.t0) / 60000) : null });
  });
  const works = pxStat_(D, roster);
  const at = Number(pxProp_().getProperty('PX_AT'));
  return { open: S.open, show: S.show, days: S.days, rooms: PX.rooms, max: PX_MAX, people: people, kp: kpPack_(D.X, 'phys'), rt: rtPack_('phys', roster), works: works, bad: bad.slice(0, 20), badN: bad.length, url: SpreadsheetApp.getActiveSpreadsheet().getUrl(), at: at ? Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm') : '' };
}
function physSet(key, s) { exKey_(key); const p = pxProp_(); if (s && Array.isArray(s.open)) p.setProperty('PX_OPEN', JSON.stringify(s.open.filter((r) => PX.rooms.indexOf(r) >= 0))); if (s && 'show' in s) p.setProperty('PX_SHOW', s.show ? '1' : '0'); if (s && (s.days === 7 || s.days === 14)) p.setProperty('PX_DAYS', String(s.days)); return pxSet_(); }
function pxWho_(sid) { const c = rtCut_(sid), p = c ? rtP_(webMe_(c[0]), c[1]) : webMe_(sid), row = pxFind_(sid); if (!row) throw new Error('คนนี้ยังไม่ได้สอบ'); return { p: p, row: row }; }
function pxSvg_(id) { try { return DriveApp.getFileById(id).getBlob().getDataAsString(); } catch (e) { return null; } }
function physView(key, sid) {   // everything needed to mark one student
  exKey_(key); const x = pxWho_(sid), row = x.row, W = PX_WRITTEN[row.set], S = PX_BANK[row.set];
  return { sid: x.p.sid, name: x.p.name, cls: x.p.cls, no: x.p.no, set: row.set, st: row.st, mark: row.mark, w: W.map((w, i) => { const v = w.v[pxVar_(x.p)]; return { title: w.title, t: v.t, f: w.f ? PX_FIG[w.f] : null, p: v.p, n: row.ink[i + 1] ? row.ink[i + 1].n : 0, svg: row.ink[i + 1] ? pxSvg_(row.ink[i + 1].id) : null }; }),
    mc: row.res ? S.map((q, n) => ({ t: q.t, r: q.r, ok: row.res.q[n][0], a: row.res.q[n][1] < 0 ? '' : q.o[row.res.q[n][1]], k: q.o[0] })) : [] };
}
function physMark(key, sid, q, pts) {
  exKey_(key); return exLocked_(() => { const x = pxWho_(sid), P = PX_WRITTEN[x.row.set][q - 1].v[pxVar_(x.p)].p; x.row.mark[q] = P.map((p, k) => { const v = pts && pts[k]; if (v == null || v === '') return null; const n = Number(v); if (!(n >= 0 && n <= p[1])) throw new Error('คะแนนเกินเต็ม'); return Math.round(n * 2) / 2; }); pxPut_(x.row, 11, [JSON.stringify(x.row.mark)]); pxOut_(x.row, x.p); const s = pxScore_(x.row, x.p); return { mark: x.row.mark, w: s.w, total: s.total }; });
}
function physReset(key, sid) {   // a fresh attempt; the old row stays in the hidden tab
  exKey_(key); return exLocked_(() => { const row = pxFind_(sid); if (!row) return 'none'; pxPut_(row, 1, [String(sid) + ' (ยกเลิก ' + Date.now() + ')']); const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PX_TAB); if (sh) { const v = sh.getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][3]) === String(sid)) sh.deleteRow(i + 1); } return 'ok'; });
}
