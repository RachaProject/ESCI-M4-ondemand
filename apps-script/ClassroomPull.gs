/* ดึงคะแนนงานจาก Google Classroom ลงแท็บ "งานคลาสรูม" ในชีตนี้ · วางเป็นไฟล์ ClassroomScore ใต้ไฟล์ Exam ในโปรเจกต์ออนดีมานด์
   ต้องเพิ่มบริการ Google Classroom API (แถบซ้าย บริการ > +) ก่อนใช้
   ใช้งาน: หน้าครู > คะแนนรวม > ดึงจาก Classroom หรือเมนู "คะแนน" ในชีต (กดซ้ำได้ทุกเมื่อ)
   กติกา: ส่งทัน = เต็ม · ส่งช้า = 70% · ไม่ส่งจนเลยกำหนด = 0 · ถ้าครูให้คะแนนไว้ใน Classroom ใช้คะแนนของครู
   อ่าน Classroom อย่างเดียว ไม่แก้และไม่ส่งคืนงาน · คะแนนที่ครูพิมพ์เองในชีตไม่ถูกลบ ยกเว้นครูให้คะแนนใน Classroom */
var CG_OLD = '__OLD_SHEET_ID__';   // ชีตเช็คงานออนไลน์ คัดลอกอีเมลที่จับคู่ไว้มาครั้งแรกครั้งเดียว หลังจากนั้นไม่ใช้แล้ว
var CG_MAIL = 'อีเมลนักเรียน';
var CG_WORKS = ['ใบงานที่ 1', 'ทรัพยากรแร่'];        // งานที่นับเป็น 5 คะแนน ต้องสะกดตรงกับชื่อใน Classroom
var CG_DUE = { 'ใบงานที่ 1': '2027-01-08', 'ทรัพยากรแร่': '2027-01-08' };   // วันสุดท้ายที่ถือว่าส่งทัน (ปี ค.ศ.-เดือน-วัน ถึงสิ้นวัน) ใช้กับทุกห้อง
var CG_LATE = 0.7;                               // ส่งช้าได้กี่ส่วนของคะแนนเต็ม
var CG_ROOMS = ['4/1', '4/5', '4/6', '4/7'];
var CG_W = { empty: 'กดส่งแต่ไม่มีไฟล์', held: 'แนบไฟล์แล้วแต่ยังไม่กดส่ง', no: 'ยังไม่ส่ง', none: 'ไม่พบบัญชีใน Classroom', redo: 'ครูเปิดไฟล์ไม่ได้ ให้ส่งใหม่' };   // คำที่ระบบเขียนลงชีต นักเรียนเห็นคำเดียวกัน
var CG_FIX = 'บัญชีที่จับคู่ไม่ได้';                      // ครูใส่รหัสนักเรียนครั้งเดียว ระบบจำไว้

function onOpen() { SpreadsheetApp.getUi().createMenu('คะแนน').addItem('ดึงคะแนนจาก Classroom', 'cgPull').addToUi(); }
function cgPull() {   // from the sheet menu, or Run in the editor (then the summary goes to the log)
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);   // asks again when a permission box was left unticked
  var r = cgRun_(new Date()); console.log(r.title + '\n' + r.text);
  try { var ui = SpreadsheetApp.getUi(); ui.alert(r.title, r.text, ui.ButtonSet.OK); } catch (e) {}
}
function scorePull(key) { exKey_(key); return cgRun_(new Date()); }   // the button on the teacher page

function cgMailTab_(ss) {   // emails already matched: copied once from the old sheet, then this tab is the only source
  var tab = ss.getSheetByName(CG_MAIL); if (tab) return tab;
  var rows; try { rows = SpreadsheetApp.openById(CG_OLD).getSheetByName(CG_MAIL).getDataRange().getValues().slice(1); } catch (e) { return null; }
  rows = rows.filter(function (r) { return r[2] && cgMails_(r[4]).length; }).map(function (r) { return ["'" + r[0], r[1], String(r[2]), r[3], r[4]]; });
  tab = ss.insertSheet(CG_MAIL); rows.unshift(['ห้อง', 'เลขที่', 'รหัสนักเรียน', 'ชื่อ-สกุล', 'อีเมล (หลายบัญชีคั่นด้วย , )']);
  tab.getRange(1, 1, rows.length, 5).setValues(rows); tab.setFrozenRows(1); return tab;
}
function cgAll_(call, field) { var out = [], t; do { var r = call(t) || {}; out = out.concat(r[field] || []); t = r.nextPageToken; } while (t); return out; }
function cgNorm_(s) { return String(s || '').replace(/^\s*(นางสาว|นาย|นาง|เด็กชาย|เด็กหญิง|น\.ส\.|ด\.ช\.|ด\.ญ\.)\s*/, '').replace(/[\s​.]+/g, '').toLowerCase(); }
function cgTitle_(s) { return String(s || '').replace(/\s+/g, ' ').trim().toLowerCase(); }
function cgMails_(s) { return String(s || '').toLowerCase().split(/[\s,;]+/).filter(function (x) { return x.indexOf('@') > 0; }); }
function cgDist_(a, b) {
  var p = [], i, j; for (j = 0; j <= b.length; j++) p[j] = j;
  for (i = 1; i <= a.length; i++) { var d = p[0]; p[0] = i; for (j = 1; j <= b.length; j++) { var k = p[j]; p[j] = Math.min(p[j] + 1, p[j - 1] + 1, d + (a[i - 1] === b[j - 1] ? 0 : 1)); d = k; } }
  return p[b.length];
}
function cgCourse_(courses, room) {
  var a = room.split('/'), short = a[0] + ('0' + a[1]).slice(-2), re = new RegExp('(^|[^\\d])(' + a[0] + '\\s*/\\s*' + a[1] + '|' + short + ')(?!\\d)');
  var hit = courses.filter(function (c) { return re.test((c.name || '') + ' ' + (c.section || '')); });
  return hit.filter(function (c) { return /ดาราศาสตร์/.test(c.name); })[0] || hit[0];
}
function cgDue_(name) { return new Date(CG_DUE[name] + 'T23:59:59+07:00'); }
function cgSentAt_(s) {   // the latest hand-in, so an empty hand-in before the due date does not hold a place
  var t = (s.submissionHistory || []).map(function (h) { return h.stateHistory; }).filter(function (h) { return h && h.state === 'TURNED_IN'; }).map(function (h) { return +new Date(h.stateTimestamp); });
  return t.length ? Math.max.apply(null, t) : +new Date(s.updateTime || s.creationTime || 0);
}
function cgDueText_(d) { var p = Utilities.formatDate(d, 'Asia/Bangkok', 'd/M/yyyy').split('/'); return p[0] + '/' + p[1] + '/' + (Number(p[2]) + 543); }

/* บัญชี Classroom -> รหัสนักเรียน คนหนึ่งมีได้หลายบัญชี: 1) อีเมลที่จับไว้แล้ว 2) รหัสในอีเมล 3) ชื่อ-สกุลตรงกันคนเดียวในห้อง */
function cgMatch_(people, accounts, mailTo) {
  var of = {}, left = [], byName = {}; people.forEach(function (p) { var k = cgNorm_(p.name); byName[k] = k in byName ? null : p; });
  var inRoom = {}; people.forEach(function (p) { inRoom[p.sid] = p; });
  accounts.forEach(function (a) {
    var sid = mailTo[a.mail]; if (sid && !inRoom[sid]) sid = null;
    if (!sid) { var h = people.filter(function (p) { return p.sid.length >= 5 && a.mail.split('@')[0].indexOf(p.sid) >= 0; }); if (h.length === 1) sid = h[0].sid; }
    if (!sid && byName[cgNorm_(a.name)]) sid = byName[cgNorm_(a.name)].sid;
    if (sid) of[a.id] = sid; else left.push(a);
  });
  left.forEach(function (a) {   // a guess for the teacher to confirm, never used by itself
    var n = cgNorm_(a.name), f = cgNorm_(String(a.name).trim().split(/\s+/)[0]), c = people.filter(function (p) { return cgDist_(cgNorm_(p.name), n) <= 2; });
    if (c.length !== 1) c = people.filter(function (p) { return f.length > 2 && cgNorm_(p.name.trim().split(/\s+/)[0]) === f; });
    a.guess = c.length === 1 ? c[0].sid + ' ' + c[0].name : '';
  });
  return { of: of, left: left };
}
function cgPts_(at, full, due) { return at <= +due ? full : Math.round(full * CG_LATE * 100) / 100; }
function cgCell_(subs, max, full, due) {   // all accounts of one student: the teacher's grade first, then on time / late / not sent
  var g = null, at = null, empty = false, held = false;
  subs.forEach(function (s) {
    var v = s.assignedGrade != null ? s.assignedGrade : s.draftGrade; if (v != null) { v = max && max !== full ? Math.round(v / max * full * 100) / 100 : v; g = g == null ? v : Math.max(g, v); }
    var file = ((s.assignmentSubmission || {}).attachments || []).length > 0;
    if (s.state !== 'TURNED_IN' && s.state !== 'RETURNED') { if (file) held = true; return; }
    if (!file) { empty = true; return; }   // pressed "mark as done" without any file
    var t = cgSentAt_(s); at = at == null ? t : Math.min(at, t);
  });
  if (g != null) return { k: 'g', v: g };
  if (at != null) return { k: at <= +due ? 'ok' : 'late', v: cgPts_(at, full, due), at: at };
  var k = held ? 'held' : empty ? 'empty' : 'no'; return { k: k, v: CG_W[k] };
}

function cgAuto() { cgRun_(new Date()); }   // สำหรับตั้งทริกเกอร์ให้ดึงเองทุกชั่วโมง
function cgRun_(now) { var lock = LockService.getDocumentLock(); lock.waitLock(60000); try { return cgDo_(now); } finally { lock.releaseLock(); } }
function cgDo_(now) {
  if (typeof Classroom === 'undefined') return { title: 'ยังดึงไม่ได้', text: 'ยังไม่ได้เพิ่มบริการ Google Classroom API ใน Apps Script (แถบซ้าย บริการ > + > Google Classroom API > เพิ่ม)' };
  scTabs_(); var here = SpreadsheetApp.getActiveSpreadsheet(), out = here.getSheetByName(CR_TAB), list = here.getSheetByName('รายชื่อ');
  var people = list.getDataRange().getValues().slice(1).map(function (r) { return { room: (String(r[0]).match(/\d+\/\d+/) || [''])[0], no: r[1], name: String(r[2]), sid: String(r[3]).trim() }; }).filter(function (p) { return p.sid; });
  var mailTo = {}, tab = cgMailTab_(here), fix = here.getSheetByName(CG_FIX);
  if (tab) tab.getDataRange().getValues().slice(1).forEach(function (r) { cgMails_(r[4]).forEach(function (m) { mailTo[m] = String(r[2]).trim(); }); });
  var fixed = []; if (fix) fix.getDataRange().getValues().slice(1).forEach(function (r) { var sid = String(r[4]).trim(); if (sid && r[2]) { fixed.push(r.slice(0, 5)); cgMails_(r[2]).forEach(function (m) { mailTo[m] = sid; }); } });

  var courses = cgAll_(function (t) { return Classroom.Courses.list({ teacherId: 'me', courseStates: ['ACTIVE'], pageToken: t }); }, 'courses');
  var W = CG_WORKS.map(function (n) { return { name: n, rooms: {}, full: null, due: cgDue_(n) }; }), note = [], left = [], noAcc = 0;
  CG_ROOMS.forEach(function (room) {
    var c = cgCourse_(courses, room); if (!c) { note.push('⚠️ ' + room + ': หาห้องใน Classroom ไม่เจอ'); return; }
    var P = people.filter(function (p) { return p.room === room; });
    var acc; try { acc = cgAll_(function (t) { return Classroom.Courses.Students.list(c.id, { pageToken: t }); }, 'students').map(function (s) { var f = s.profile || {}; return { id: s.userId, name: (f.name || {}).fullName || '', mail: String(f.emailAddress || '').toLowerCase() }; }); }
    catch (e) { note.push('⚠️ ' + room + ' (' + c.name + '): อ่านรายชื่อนักเรียนไม่ได้ · ' + e.message); return; }
    var M = cgMatch_(P, acc, mailTo); M.left.forEach(function (a) { left.push([room, a.name, a.mail, a.guess, '']); });
    var has = {}; Object.keys(M.of).forEach(function (id) { has[M.of[id]] = 1; }); noAcc += P.filter(function (p) { return !has[p.sid]; }).length;
    var cw = cgAll_(function (t) { return Classroom.Courses.CourseWork.list(c.id, { pageToken: t }); }, 'courseWork');
    W.forEach(function (w) {
      var x = cw.filter(function (k) { return cgTitle_(k.title) === cgTitle_(w.name); })[0]; if (!x) { note.push('⚠️ ' + room + ': ไม่มีงานชื่อ "' + w.name + '"'); return; }
      if (x.maxPoints && !w.full) w.full = x.maxPoints;
      var subs = {}; cgAll_(function (t) { return Classroom.Courses.CourseWork.StudentSubmissions.list(c.id, x.id, { pageToken: t }); }, 'studentSubmissions').forEach(function (s) { var sid = M.of[s.userId]; if (sid) (subs[sid] = subs[sid] || []).push(s); });
      w.rooms[room] = { max: x.maxPoints, subs: subs, people: P, has: has };
    });
  });

  var web = cgWeb_(), v = out.getDataRange().getValues(), rowOf = {}; v.forEach(function (r, i) { if (i >= 5) rowOf[String(r[3]).trim()] = i; });
  var last = 4; v[0].forEach(function (h, i) { if (i >= 4 && String(h).trim()) last = i + 1; });
  var lines = [];
  W.forEach(function (w) {
    var rooms = Object.keys(w.rooms); if (!rooms.length) return;
    var col = -1; v[0].forEach(function (h, i) { if (i >= 4 && cgTitle_(h) === cgTitle_(w.name)) col = i; });
    var isNew = col < 0; if (isNew) col = last++;
    w.full = w.full || 10;
    var use = isNew ? 'นับ' : v[4][col], where = isNew ? '' : v[3][col];
    out.getRange(1, col + 1, 5, 1).setValues([[w.name], [w.full], [cgDueText_(w.due)], [where], [use]]);
    var open = now < w.due, auto = [w.full, Math.round(w.full * CG_LATE * 100) / 100], n = v.length - 5, cells = [], cnt = {}, k;
    for (k = 0; k < n; k++) cells.push([col < v[k + 5].length ? v[k + 5][col] : '']);
    rooms.forEach(function (room) {
      var R = w.rooms[room], c = cnt[room] = { g: 0, ok: 0, late: 0, no: 0, hand: 0, none: 0, web: 0, redo: [], empty: [], held: [] };
      R.people.forEach(function (p) {
        var i = rowOf[p.sid]; if (i == null) return; var old = cells[i - 5][0], x = cgCell_(R.subs[p.sid] || [], R.max, w.full, w.due), num = String(old).trim() !== '' && isFinite(Number(old));
        if (!R.has[p.sid]) x = { k: 'none', v: CG_W.none };
        var b = web[p.sid + '|' + cgTitle_(w.name)];   // sent on our own site, or the teacher asked for it again
        if (b && x.k !== 'g') {
          if (b.st === WEB_OK) { var pt = cgPts_(b.at, w.full, w.due); if (typeof x.v !== 'number' || pt >= x.v) x = { k: 'web', v: pt }; }
          else if (!(x.at > b.at)) x = { k: 'redo', v: CG_W.redo };
        }
        var mine = ['ส่งแล้ว', 'ส่งช้า', 'ไม่ส่ง', CG_W.no, CG_W.empty, CG_W.held, CG_W.none, CG_W.redo], word = String(old).trim() !== '' && !num && mine.indexOf(String(old).trim()) < 0;
        var hand = x.k !== 'g' && (word || (num && (typeof x.v !== 'number' || auto.indexOf(Number(old)) < 0)));   // typed by the teacher: stays
        if (hand) { c.hand++; return; }
        if (x.k === 'empty' || x.k === 'held' || x.k === 'redo') c[x.k].push(p.no); else c[x.k]++;
        cells[i - 5][0] = x.v;   // a word is only read as 0 after the due date (scWorks_)
      });
    });
    out.getRange(6, col + 1, n, 1).setValues(cells);
    lines.push(w.name + ' (เต็ม ' + w.full + ' · ส่งทันถึง ' + cgDueText_(w.due) + ')');
    rooms.forEach(function (r) { var c = cnt[r]; lines.push('   ' + r + ': ส่งทัน ' + c.ok + ' · ส่งช้า ' + c.late + ' · ยังไม่ส่ง ' + c.no + (c.g ? ' · ครูให้คะแนนใน Classroom ' + c.g : '') + (c.hand ? ' · ครูพิมพ์เอง ' + c.hand : '') + (c.web ? ' · ส่งในเว็บ ' + c.web : '') + (c.none ? ' · ไม่พบบัญชี ' + c.none : '')); if (c.held.length) lines.push('      แนบไฟล์แล้วแต่ยังไม่กดส่ง เลขที่ ' + c.held.join(', ')); if (c.redo.length) lines.push('      รอส่งใหม่ เลขที่ ' + c.redo.join(', ')); if (c.empty.length) lines.push('      กดส่งแต่ไม่มีไฟล์ เลขที่ ' + c.empty.join(', ')); });
    if (open) lines.push('   ยังไม่ถึงกำหนด คนที่ยังไม่ส่งจึงยังไม่คิดเป็น 0');
  });

  if (!fix && left.length) fix = here.insertSheet(CG_FIX);
  if (fix) {
    var rows = [['ห้อง', 'ชื่อใน Classroom', 'อีเมล', 'น่าจะเป็น', 'รหัสนักเรียน (ครูใส่ช่องนี้)']].concat(left, fixed);
    fix.clearContents(); fix.getRange(1, 1, rows.length, 5).setValues(rows); fix.getRange(1, 1, 1, 5).setFontWeight('bold'); fix.setFrozenRows(1);
  }
  if (left.length) note.push('⚠️ จับคู่ไม่ได้ ' + left.length + ' บัญชี ดูแท็บ "' + CG_FIX + '" ใส่รหัสนักเรียนแล้วดึงใหม่ (ครูหรือคนที่ย้ายออกแล้ว เว้นว่างได้)');
  if (noAcc) note.push('⚠️ นักเรียน ' + noAcc + ' คน ยังไม่พบบัญชีใน Classroom');
  PropertiesService.getScriptProperties().setProperty('CG_AT', String(+now));
  return { title: 'ดึงคะแนนจาก Classroom แล้ว', text: lines.concat(note.length ? [''].concat(note) : []).join('\n') };
}

/* ---------- ส่งงานในเว็บ สำหรับคนที่ส่งใน Classroom ไม่ได้ ----------
   รูปเข้า Drive ของครู โฟลเดอร์ WEB_DIR แยกห้องและงาน ไม่แชร์ให้ใคร · แท็บ "ส่งในเว็บ" 1 แถวต่อ 1 คน 1 งาน ส่งใหม่ทับแถวเดิม (ไฟล์เก่ายังอยู่) */
var WEB_TAB = 'ส่งในเว็บ', WEB_DIR = 'งานนักเรียน ดาราศาสตร์ (ส่งในเว็บ)', WEB_OK = 'ส่งแล้ว', WEB_REDO = 'ให้ส่งใหม่';
function cgWeb_() {   // 'sid|work' -> its row
  var m = {}; scVals_(WEB_TAB).forEach(function (r, i) { if (i && r[4]) m[String(r[4]).trim() + '|' + cgTitle_(r[5])] = { row: i + 1, when: String(r[0]), n: Number(r[6]) || 0, st: String(r[7]), at: Number(r[8]), ids: String(r[9] || '').split(',').filter(String), times: Number(r[10]) || 0 }; });
  return m;
}
function webPut_(me, work, st, ids) {   // write the row, then the mark on the works tab
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(WEB_TAB), now = Date.now();
  if (!sh) { sh = ss.insertSheet(WEB_TAB); sh.getRange('A:K').setNumberFormat('@'); sh.getRange(1, 1, 1, 11).setValues([['เวลา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'งาน', 'จำนวนไฟล์', 'สถานะ', 'เวลา (ระบบใช้)', 'ไฟล์ (ระบบใช้)', 'ส่งกี่ครั้ง']]); sh.setFrozenRows(1); }
  var o = cgWeb_()[me.sid + '|' + cgTitle_(work)], row = o ? o.row : sh.getLastRow() + 1; ids = ids || (o ? o.ids : []);
  sh.getRange(row, 1, 1, 11).setValues([[Utilities.formatDate(new Date(now), 'Asia/Bangkok', 'd/M HH:mm'), me.cls, String(me.no), me.name, me.sid, work, String(ids.length), st, String(now), ids.join(','), String((o ? o.times : 0) + (st === WEB_OK ? 1 : 0))]]);
  var out = ss.getSheetByName(CR_TAB), v = out.getDataRange().getValues(), col = -1, i = -1;
  v[0].forEach(function (h, c) { if (c >= 4 && cgTitle_(h) === cgTitle_(work)) col = c; }); v.forEach(function (r, k) { if (k >= 5 && String(r[3]).trim() === me.sid) i = k; });
  if (col < 0 || i < 0) return; var full = Number(v[1][col]) || 10, old = v[i][col], due = cgDueOf_(scTxt_(v[2][col])), auto = [full, Math.round(full * CG_LATE * 100) / 100];
  if (st === WEB_OK && String(old).trim() !== '' && isFinite(Number(old)) && auto.indexOf(Number(old)) < 0) return;   // a score typed by the teacher stays
  out.getRange(i + 1, col + 1, 1, 1).setValues([[st === WEB_OK ? (due ? cgPts_(now, full, due) : full) : CG_W.redo]]);
}
function webLock_(fn) { var l = LockService.getDocumentLock(); l.waitLock(90000); try { return fn(); } finally { l.releaseLock(); } }
function webDir_(name, parent) { var it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name); return it.hasNext() ? it.next() : (parent || DriveApp).createFolder(name); }
function workSend(q) {   // { sid, token, work, files: [{ t: 'jpg' | 'pdf', d: base64 }] }
  var me = who_(q && q.sid, q && q.token); if (!me) throw new Error('SESSION');
  var w = scWorks_(scClass_(), me).filter(function (x) { return x.name === q.work && x.count; })[0]; if (!w) throw new Error('ไม่พบงานนี้ แจ้งครู');
  var old = cgWeb_()[me.sid + '|' + cgTitle_(w.name)]; if (old && old.times >= 10) throw new Error('ส่งงานนี้ครบ 10 ครั้งแล้ว แจ้งครู');
  var fs = q.files || []; if (!fs.length || fs.length > 5) throw new Error('เลือกได้ 1–5 ไฟล์');
  var blobs = fs.map(function (f, i) {
    var b = null; try { b = Utilities.base64Decode(String(f.d)); } catch (e) {}
    var u = function (k) { return b[k] & 255; }, n = b ? b.length : 0, pdf = f.t === 'pdf';
    var good = n > 2000 && n < 11e6 && (pdf ? u(0) === 37 && u(1) === 80 && u(2) === 68 && u(3) === 70 : u(0) === 255 && u(1) === 216 && u(n - 2) === 255 && u(n - 1) === 217);
    if (!good) throw new Error('ไฟล์ที่ ' + (i + 1) + ' มาไม่ครบ ลองส่งอีกครั้ง');
    return Utilities.newBlob(b, pdf ? 'application/pdf' : 'image/jpeg', me.cls.replace('/', '-') + ' เลขที่ ' + me.no + ' ' + me.name + ' ' + me.sid + ' · ' + w.name + ' (' + (i + 1) + ')' + (pdf ? '.pdf' : '.jpg'));
  });
  var ids; try { var dir = webLock_(function () { return webDir_(w.name, webDir_(me.cls.replace('/', '-'), webDir_(WEB_DIR))); }); ids = blobs.map(function (b) { return dir.createFile(b).getId(); }); }
  catch (e) { throw new Error('ระบบรับรูปยังไม่พร้อม ลองใหม่หรือแจ้งครู'); }
  webLock_(function () { webPut_(me, w.name, WEB_OK, ids); });
  return { n: ids.length };
}
function webMe_(sid) { var p = getRoster_().filter(function (x) { return x.sid === String(sid); })[0]; if (!p) throw new Error('ไม่พบนักเรียน'); return p; }
function scoreWeb(key) { exKey_(key); return scVals_(WEB_TAB).slice(1).filter(function (r) { return r[4]; }).map(function (r) { return { when: String(r[0]), cls: String(r[1]), no: String(r[2]), name: String(r[3]), sid: String(r[4]), work: String(r[5]), n: Number(r[6]) || 0, st: String(r[7]), at: Number(r[8]) }; }).sort(function (a, b) { return b.at - a.at; }); }
function scoreView(key, sid, work) {   // the pictures themselves, so it opens whatever Google account the browser uses
  exKey_(key); var o = cgWeb_()[String(sid) + '|' + cgTitle_(work)]; if (!o || !o.ids.length) throw new Error('ไม่มีไฟล์');
  return o.ids.map(function (id) { var b = DriveApp.getFileById(id).getBlob(); return { t: b.getContentType(), d: Utilities.base64Encode(b.getBytes()) }; });
}
function scoreRedo(key, sid, work) { exKey_(key); var me = webMe_(sid); webLock_(function () { webPut_(me, work, WEB_REDO, null); }); return scoreWeb(key); }   // the file will not open: ask for it again

/* ---------- สิ่งที่นักเรียนเห็น ---------- */
function cgDueOf_(t) { var m = String(t).match(/^(\d+)\/(\d+)\/(\d{4})$/); if (!m) return null; var y = Number(m[3]); return new Date(Date.UTC(y > 2400 ? y - 543 : y, m[2] - 1, m[1], 16, 59, 59)); }
function scWorks_(C, me, bad) {   // one student's works: r = 0..1 when it counts, null while waiting · w.k names a problem the student can fix
  const row = C.by[me.sid] || [], room = scRoom_(me.cls)[0], K = {}; Object.keys(CG_W).forEach((k) => { K[CG_W[k]] = k; }); C.web = C.web || cgWeb_();
  return C.works.filter((w) => w.use && (!w.rooms.length || !room || w.rooms.indexOf(room) >= 0)).map((w) => {
    const raw = row[w.c], t = scTxt_(raw), n = Number(t), o = { name: w.name, full: w.full, due: w.due, use: w.use, count: w.count, r: null, t: 'รอครูตรวจ' }, b = C.web[me.sid + '|' + cgTitle_(w.name)];
    if (b && b.st === WEB_OK) o.web = b.n + ' ไฟล์ · ' + b.when; o.can = w.count && (t === '' || !!K[t]);   // can = show the upload button
    if (t === '') return o; if (t === '-' || t === 'ยกเว้น') { o.t = 'ยกเว้น'; o.count = false; return o; }
    if (K[t]) { const due = cgDueOf_(w.due); o.t = t; o.k = K[t]; if (o.k !== 'none' && (!due || new Date() > due)) o.r = 0; return o; }   // not a zero until the due date has passed
    if (t in CR_WORD) { o.t = t; if (w.badFull) return o; if (!w.full || CR_WORD[t] === 0) o.r = CR_WORD[t]; else o.t = t + ' รอครูตรวจ'; return o; }
    if (raw instanceof Date || !isFinite(n) || !w.full || n < 0 || n > w.full) { if (bad) bad.push(me.cls + ' เลขที่ ' + me.no + ' · งาน "' + w.name + '" ช่อง "' + t + '" อ่านไม่ได้'); return o; }
    o.r = n / w.full; o.t = n + '/' + w.full; return o;
  });
}
function homeInfo(sid, token) {   // the student home page: everything in one call
  const me = who_(sid, token); if (!me) throw new Error('SESSION');
  const prog = myProgress(sid, token), out = { prog: prog, exam: null, score: null };
  try { out.exam = examInfo(sid, token); } catch (e) {}
  try {
    const show = scShow_(), x = out.exam, works = scWorks_(scClass_(), me), at = Number(PropertiesService.getScriptProperties().getProperty('CG_AT'));
    if (!out.exam) return out;
    const s = scOne_(prog, { st: x.state, total: x.result ? x.result.total : null }, scLab_().by[me.sid], works); s.show = show;
    if (!show) { s.cr = s.labG = s.labI = null; s.crDid = 0; works.forEach((w) => { if (!w.k) w.t = w.r > 0 ? 'ส่งแล้ว ✓' : ''; w.r = null; }); scSum_(s); }   // before the teacher announces: sent or not, but no score
    if (at) s.crAt = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm');
    s.send = true; s.works = works; out.score = s;
  } catch (e) {}
  return out;
}

/* ประตูรับคำสั่งจากหน้าเว็บ ชุดนี้ใช้แทนของไฟล์ Exam และ Code (ไฟล์นี้อยู่ล่างสุดของไฟล์สคริปต์) */
function doPost(e) {
  const F = { checkId, setPassword, login, myProgress, saveResult, lessonCtx, getDashboard, resetPassword, resetTestUsers,
    examInfo, examStart, examSave, examSubmit, examAdmin, examSet, examReset, examDemo, homeInfo, scoreAdmin, scoreSet, scorePull, workSend, scoreWeb, scoreView, scoreRedo };
  let out;
  try { const q = JSON.parse(e.postData.contents); if (!F[q.fn]) throw new Error('unknown'); out = { ok: true, data: F[q.fn].apply(null, q.args || []) }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
