/* ===== ดาราศาสตร์ ม.5 · สอบกลางภาค 20 คะแนน 50 นาที =====
   แยกจาก ม.4 ทั้งหมด: รายชื่ออยู่แท็บ "รายชื่อ ม.5" ผลสอบอยู่แท็บ "สอบ ม.5" · นักเรียน ม.5 เรียกฟังก์ชันของ ม.4 ไม่ได้ (who_ ของ ม.4 ไม่รู้จัก) และ ม.4 เรียกของ ม.5 ไม่ได้
   ข้อสอบ เฉลย และรายชื่ออยู่ใน Earth5Bank.gs ห้ามขึ้น GitHub */
const E5 = { min: 50, netMin: 10, rooms: ['5/1', '5/5', '5/6', '5/7', '5/8'] }, E5_LIST = 'รายชื่อ ม.5', E5_HID = 'ม.5 รายคน', E5_TAB = 'สอบ ม.5', E5_TEST = 'ทดสอบ ม.5';
function e5Read_() {   // the roster tab is made once from the bank; after that the teacher edits it in the sheet
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(E5_LIST);
  if (!sh) { sh = ss.insertSheet(E5_LIST); sh.getRange('D:D').setNumberFormat('@'); const rows = [['ห้อง', 'เลขที่', 'ชื่อ-นามสกุล', 'รหัสนักเรียน']].concat(E5_ROSTER, [1, 2, 3, 4, 5].map((i) => [E5_TEST, i, 'ผู้ทดสอบ ม.5 ' + i, String(99010 + i)])); sh.getRange(1, 1, rows.length, 4).setValues(rows); sh.setFrozenRows(1); }
  return sh.getDataRange().getValues().slice(1).filter((r) => r[0] && r[3]).map((r) => ({ cls: String(r[0]), no: Number(r[1]), name: String(r[2]), sid: String(r[3]).trim(), m5: 1 }));
}
const e5Find_ = (sid) => { const c = rtCut_(sid); if (c) { const p = e5Find_(c[0]); return p && rtP_(p, c[1]); } sid = String(sid || '').trim(); return sid ? e5List_().filter((p) => p.sid === sid)[0] || null : null; }, e5Any_ = (sid) => student_(sid) || e5Find_(sid);
/* เข้าสู่ระบบ: ชุดนี้แทนของเดิมในไฟล์ Code รับทั้ง ม.4 และ ม.5 */
function checkId(sid) { const st = e5Any_(sid); if (!st) throw new Error('ไม่พบรหัสนักเรียนนี้ ตรวจสอบอีกครั้ง หรือแจ้งครู'); return { name: st.name, cls: st.cls, no: st.no, hasPw: !!pwRow_(st.sid) }; }
const isTest_ = (p) => p.cls === TEST_CLASS || p.cls === E5_TEST;
function resetPassword(key, sid) { exKey_(key); const st = e5Any_(sid), r = pwRow_(sid); if (r) pwSheet_().deleteRow(r.i); if (st && isTest_(st)) PropertiesService.getScriptProperties().setProperty('TP_' + st.sid, String(Date.now())); return 'ok'; }   // for a test account this also opens 30 minutes to set the new password
function setPassword(sid, pw) {
  const st = e5Any_(sid); if (!st) throw new Error('ไม่พบรหัสนักเรียนนี้'); pw = String(pw || ''); if (pw.length < 4) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 4 ตัว');
  if (isTest_(st) && Date.now() - Number(PropertiesService.getScriptProperties().getProperty('TP_' + st.sid) || 0) > 30 * 60000) throw new Error('บัญชีทดสอบนี้ยังไม่เปิดใช้ ให้ครูกดเปิดในหน้าครูก่อน');   // test accounts can open every exam, so a student must not be able to claim one
  const salt = Utilities.getUuid(), ver = String(Date.now()), hash = hex_(salt + pw), lock = LockService.getScriptLock(); lock.waitLock(25000);
  try { if (pwRow_(st.sid)) throw new Error('รหัสนี้ตั้งรหัสผ่านไว้แล้ว ถ้าลืมให้แจ้งครูรีเซ็ต'); pwSheet_().appendRow([st.sid, hash, salt, ver]); } finally { lock.releaseLock(); }
  return e5Sess_(st, { ver: ver });
}
function login(sid, pw) { const st = e5Any_(sid), r = st && pwRow_(st.sid); if (!r || hex_(r.salt + String(pw || '')) !== r.hash) throw new Error('รหัสนักเรียนหรือรหัสผ่านไม่ถูกต้อง'); return e5Sess_(st, r); }
const e5Sess_ = (st, r) => { const s = session_(st, r); if (st.m5) s.me.m5 = 1; return s; };
function e5Me_(sid, token) { const st = e5Find_(sid), id = st && (st.sid0 || st.sid), pw = st && !student_(id) && pwRow_(id); if (!pw || !token || token_(id, pw.ver) !== String(token)) throw new Error('SESSION'); return st; }

/* ---------- แถวของแต่ละคน ---------- */
const e5Pack_ = (Q, W, F) => { const X = W.reduce((a, w) => a.concat(w.x), []); return { Q: Q, W: W, F: F, X: X, IT: Q.map((q, i) => ['m' + i, 'ปรนัย ' + (i + 1), 1]).concat(X.map((x) => [x.id, 'ข้อ ' + (10 + Number(x.id[0])) + ' ' + x.id.slice(1), x.p])) }; };
const E5_B1 = e5Pack_(E5_Q, E5_W, E5_FIG), E5_B2 = e5Pack_(RT_E5, RT_E5W, RT_E5F), e5B_ = (sid) => /#2$/.test(String(sid)) ? E5_B2 : E5_B1, E5_X = E5_B1.X, E5_IT = E5_B1.IT;   // B2 = the new paper of the second retake
function e5Sheet_() { const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(E5_HID); if (!sh) { sh = ss.insertSheet(E5_HID); sh.appendRow(['รหัสนักเรียน', 'เริ่ม', 'ลำดับข้อ', 'คำตอบ', 'สถานะ', 'จบ', 'ผล', 'ครูให้คะแนน']); sh.getRange('A:A').setNumberFormat('@'); sh.hideSheet(); } return sh; }
const e5Obj_ = (r, i) => { const j = (x, d) => x ? JSON.parse(x) : d; return { i: i, sid: String(r[0]), t0: Number(r[1]), paper: j(r[2], null), save: j(r[3], { m: {}, w: {}, leaves: 0 }), st: String(r[4]), tE: Number(r[5]) || 0, res: j(r[6], null), mark: j(r[7], {}) }; };
const e5All_ = () => e5Sheet_().getDataRange().getValues().slice(1).map((r, i) => e5Obj_(r, i + 2));
function e5Row_(sid) { const v = e5Sheet_().getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(sid)) return e5Obj_(v[i], i + 1); return null; }
const e5Put_ = (row, col, val) => e5Sheet_().getRange(row.i, col, 1, val.length).setValues([val]), e5End_ = (row) => row.t0 + E5.min * 60000, e5Due_ = (row) => row.st === 'do' && Date.now() > e5End_(row) + E5.netMin * 60000;
function e5Set_() { const p = PropertiesService.getScriptProperties(); let open = []; try { open = JSON.parse(p.getProperty('E5_OPEN') || '[]'); } catch (e) {} return { open: open, show: p.getProperty('E5_SHOW') === '1' }; }
const e5Room_ = (p) => scRoom_(p.cls)[0] || '';
function e5Clean_(d) {
  const n = (v, b) => { v = Math.round(Number(v)); return isFinite(v) ? Math.max(0, Math.min(b, v)) : 0; }, o = { m: {}, w: {}, t: {}, leaves: n(d && d.leaves, 99), idle: n(d && d.idle, 99), auto: d && d.auto ? 1 : 0, rev: n(d && d.rev, 1e6) };
  for (let k = 0; k < 10; k++) { const a = d && d.m && d.m[k]; if (a != null) o.m[k] = a === -1 ? -1 : n(a, 4); } for (let k = 0; k < 15; k++) if (d && d.t && d.t[k]) o.t[k] = n(d.t[k], 3600);
  e5B_(d && d.sid).X.forEach((x) => { const a = d && d.w && d.w[x.id]; if (a == null) return; o.w[x.id] = x.y === 'sel' ? (a === '' || a === -1 ? -1 : n(a, x.o.length - 1)) : String(a).slice(0, x.y === 'num' ? 20 : 1500); });
  return o;
}
function e5Merge_(a, b) { const nw = (b.rev || 0) >= (a.rev || 0), f = (k) => nw ? Object.assign({}, a[k], b[k]) : Object.assign({}, b[k], a[k]); return { m: f('m'), w: f('w'), t: f('t'), leaves: Math.max(a.leaves || 0, b.leaves), idle: Math.max(a.idle || 0, b.idle), auto: a.auto || b.auto ? 1 : 0, rev: Math.max(a.rev || 0, b.rev) }; }
function e5Num_(t) { t = String(t == null ? '' : t).replace(/[๐-๙]/g, (c) => c.charCodeAt(0) - 3664).replace(/[−–]/g, '-').replace(/,(?=\d{3})/g, '').replace(',', '.'); const m = t.match(/-?\d+(\.\d+)?/g); return m && m.length === 1 ? Number(m[0]) : null; }
function e5Grade_(row, save) {   // item id -> points; null = the teacher still has to read it
  const g = {}, BX = e5B_(row.sid).X; row.paper.o.forEach((n, k) => { const a = save.m[k]; g['m' + n] = a != null && a >= 0 && row.paper.p[k][a] === 0 ? 1 : 0; });
  const ok = (x) => x.y === 'num' ? (() => { const v = e5Num_(save.w[x.id]); return v != null && Math.abs(v - x.a) < 0.05; })() : save.w[x.id] === x.a;
  BX.forEach((x) => { if (x.y === 'text') g[x.id] = String(save.w[x.id] || '').trim() ? null : 0; else g[x.id] = ok(x) && (!x.pair || ok(BX.filter((z) => z.id === x.pair)[0])) ? x.p : 0; });
  return g;
}
function e5Score_(row) { const g = Object.assign({}, row.res); Object.keys(row.mark).forEach((k) => { if (row.mark[k] != null && g[k] === null) g[k] = row.mark[k]; }); let p1 = 0, p2 = 0, wait = 0; e5B_(row.sid).IT.forEach((it, i) => { const v = g[it[0]]; if (v == null) wait++; else if (i < 10) p1 += v; else p2 += v; }); return { g: g, p1: p1, p2: Math.round(p2 * 100) / 100, wait: wait, total: wait ? null : Math.round((p1 + p2) * 100) / 100 }; }
function e5Finish_(row, me, save, at) { e5Put_(row, 4, [JSON.stringify(save), 'done', at, JSON.stringify(e5Grade_(row, save))]); row = e5Row_(row.sid); e5Out_(row, me); return row; }
const e5Tick_ = (row, me) => e5Due_(row) ? e5Finish_(row, me, row.save, e5End_(row)) : row;
function e5Out_(row, me) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(E5_TAB); if (!sh) { sh = ss.insertSheet(E5_TAB); sh.appendRow(['ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'ตอนที่ 1 (10)', 'ตอนที่ 2 (10)', 'รวม (20)', 'รอครูตรวจ (ช่อง)', 'ออกจากหน้า', 'ส่งอัตโนมัติ', 'นาที'].concat(E5_IT.map((x) => x[1] + ' (' + x[2] + ')'))); sh.getRange('D:D').setNumberFormat('@'); sh.setFrozenRows(1); }
  const s = e5Score_(row), b = (x) => x == null ? '' : x, line = [me.cls, me.no, me.name, me.sid, s.p1, s.p2, b(s.total), s.wait, row.save.leaves || 0, row.save.auto ? 'ใช่' : '', Math.round((row.tE - row.t0) / 6000) / 10].concat(e5B_(row.sid).IT.map((x) => b(s.g[x[0]])));
  const v = sh.getDataRange().getValues(); let at = 0; for (let i = 1; i < v.length; i++) if (String(v[i][3]) === me.sid) at = i + 1; if (at) sh.getRange(at, 1, 1, line.length).setValues([line]); else sh.appendRow(line); if (me.rt) rtPut_('m5', me, { k: me.rt, v: s.total });
}

/* ---------- นักเรียน ---------- */
function e5Info(sid, token) {
  memOn_();
  const me = e5Me_(sid, token); let row = e5Row_(me.sid); if (row && e5Due_(row)) row = exLocked_(() => e5Tick_(e5Row_(me.sid), me));
  if (me.rt) return { open: rtCan_('m5', me), st: row ? row.st : 'none', min: E5.min, score: null };
  const S = e5Set_(), o = { open: me.cls === E5_TEST || S.open.indexOf(e5Room_(me)) >= 0, st: row ? row.st : 'none', min: E5.min, score: null }; if (row && row.st === 'done' && S.show) { const s = e5Score_(row); o.score = { p1: s.p1, p2: s.p2, total: s.total }; }
  const D = e5Data_(), at = Number(PropertiesService.getScriptProperties().getProperty('E5_AT')); o.all = e5Sum_(me, row, D); o.all.show = S.show; if (at) o.all.at = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm'); const real = o.all.ed.mid || o.all.mid0 == null ? o.all.mid : o.all.mid0; if (!S.show) { o.all.cw = o.all.pj = o.all.mid = null; delete o.all.mid0; delete o.all.rt; kpHide_(o.all); e5Tot_(o.all); } o.ac = acMine_(me.sid); o.am = amMine_(me, o.ac); o.gd = gdFor_('m5', me); o.rt = rtInfo_('m5', me, real, S.show); return o;
}
/* คะแนนเก็บ ม.5 ก่อนกลางภาค 25 = งานใน Classroom 15 (เฉพาะเทอม 2) + ชิ้นงาน 10 (ครูเพิ่มและกรอกในหน้าเว็บ) */
const E5_MAX = { cw: 15, pj: 10, mid: 20 }, E5_FROM = '2026-10-15';   // งานที่สร้างก่อนวันนี้เป็นของเทอม 1 ไม่ดึง
const E5_POSTED = { '5/1|การเกิดเมฆ': '2026-11-03', '5/1|เสถียรภาพของอากาศ': '2026-11-10', '5/1|แนวปะทะอากาศ': '2026-11-17', '5/5|การเกิดเมฆ': '2026-11-04', '5/5|เสถียรภาพของอากาศ': '2026-11-11', '5/5|แนวปะทะอากาศ': '2026-11-18', '5/6|การเกิดเมฆ': '2026-11-04', '5/6|เสถียรภาพของอากาศ': '2026-11-11', '5/6|แนวปะทะอากาศ': '2026-11-18',
  '5/7|ใบงาน การเกิดเมฆ': '2026-11-03', '5/7|เสถียรภาพของอากาศ': '2026-11-10', '5/7|แนวปะทะอากาศ': '2026-11-17', '5/8|การเกิดเมฆ': '2026-11-02', '5/8|เสถียรภาพอากาศ': '2026-11-09', '5/8|แนวปะทะอากาศ': '2026-11-16' };   // วันที่โพสต์จริงตามหน้า Classroom
const E5_Z = { rooms: E5.rooms, people: () => e5List_(), wk: 'งาน ม.5', sub: 'ส่งงาน ม.5', posted: E5_POSTED, at: 'E5_AT', fix: 'บัญชี ม.5 ที่จับคู่ไม่ได้', pick: (cw) => { const known = {}; Object.keys(E5_POSTED).forEach((k) => { known[cgTitle_(k.split('|')[1])] = 1; }); return cw.filter((x) => known[cgTitle_(x.title)] || new Date(x.scheduledTime || x.creationTime) >= new Date(E5_FROM + 'T00:00:00+07:00')); } };
function e5Pull(key) { exKey_(key); if (typeof Classroom === 'undefined') throw new Error('ยังไม่ได้เพิ่มบริการ Google Classroom API'); const lock = LockService.getDocumentLock(); lock.waitLock(60000); try { return amPull_(key, () => pxPull_(E5_Z)); } finally { lock.releaseLock(); } }
function e5Data_() { return { works: pxWorks_(E5_Z), subs: pxSubs_(E5_Z), days: Number(PropertiesService.getScriptProperties().getProperty('E5_DAYS')) || 7, X: kpData_() }; }
function e5Sum_(me, row, D) {
  const room = e5Room_(me), C = D.works.filter((w) => w.room === room && w.use).map((w) => kpFix_(D.X, 'm5', me.sid, Object.assign(pxOne_(w, D.subs[me.sid + '|' + cgTitle_(w.name)], D.days), { count: true }))), P = kpWorks_(D.X, 'm5', me), did = (L) => L.filter((w) => w.count && w.r != null), part = (L, mx) => { const d = did(L); return d.length ? sc1_(d.reduce((a, w) => a + w.r, 0) / d.length * mx) : null; };
  const o = { max: E5_MAX, works: C.concat(P), crDid: did(C).length, pjDid: did(P).length, p1: null, p2: null, cw: part(C, E5_MAX.cw), pj: part(P, E5_MAX.pj) }, s = row && row.st === 'done' ? e5Score_(row) : null; o.mid = s ? s.total : null; if (s) { o.p1 = s.p1; o.p2 = s.p2; }
  rtMid_(D.X, 'm5', me.sid, o); kpParts_(D.X, 'm5', me.sid, o); return e5Tot_(o);
}
function e5Tot_(o) { return kpTotal_(o, o.max, ['cw', 'pj'], ['mid']); }
function e5Give_(row) {
  const o = { id: row.t0, st: row.st, left: e5End_(row) - Date.now(), save: row.save }; if (row.st === 'done') return o;
  const B = e5B_(row.sid); o.fig = B.F; o.q = row.paper.o.map((n, k) => ({ t: B.Q[n].t, f: B.Q[n].f || null, o: row.paper.p[k].map((i) => B.Q[n].o[i]) }));
  o.w = B.W.map((w) => ({ t: w.t, f: w.f || null, h: w.h || '', credit: w.credit || '', x: w.x.map((x) => ({ id: x.id, y: x.y, l: x.l, o: x.o, u: x.u, g: x.g, f: x.f, p: x.p })) })); return o;
}
function e5Start(sid, token) {
  const me = e5Me_(sid, token), old = e5Row_(me.sid); if (old) return e5Give_(e5Due_(old) ? exLocked_(() => e5Tick_(e5Row_(me.sid), me)) : old);
  if (me.rt ? !rtCan_('m5', me) : me.cls !== E5_TEST && e5Set_().open.indexOf(e5Room_(me)) < 0) throw new Error('CLOSED');
  const paper = JSON.stringify({ o: exMix_([0, 1, 2, 3, 4, 5, 6, 7, 8, 9]), p: E5_Q.map(() => exMix_([0, 1, 2, 3, 4])) });
  exLocked_(() => { if (!e5Row_(me.sid)) e5Sheet_().appendRow([me.sid, Date.now(), paper, '', 'do', '', '', '']); }); return e5Give_(e5Row_(me.sid));
}
function e5Save(d) { const me = e5Me_(d && d.sid, d && d.token), row = e5Row_(me.sid); if (!row || row.st !== 'do') return 'closed'; e5Put_(row, 4, [JSON.stringify(e5Merge_(row.save, e5Clean_(d)))]); return 'ok'; }
function e5Submit(d) { const me = e5Me_(d && d.sid, d && d.token); return exLocked_(() => { const row = e5Row_(me.sid); if (!row) throw new Error('ยังไม่ได้เริ่มสอบ'); if (row.st === 'do') e5Finish_(row, me, e5Merge_(row.save, e5Clean_(d)), Date.now()); return { st: 'done' }; }); }

/* ---------- ครู ---------- */
function e5Admin(key) {
  exKey_(key); const list = exLocked_(e5List_), who = {}; list.forEach((p) => { who[p.sid] = p; }); let rows = e5All_();
  if (rows.some((r) => who[r.sid] && e5Due_(r))) { exLocked_(() => rows.filter((r) => who[r.sid] && e5Due_(r)).forEach((r) => e5Tick_(e5Row_(r.sid), who[r.sid]))); rows = e5All_(); }
  const by = {}, hasPw = {}; rows.forEach((r) => { by[r.sid] = r; }); pwSheet_().getDataRange().getValues().slice(1).forEach((r) => { hasPw[String(r[0])] = 1; }); const todo = [], full = [], S = e5Set_(), D = e5Data_(), X = D.X;
  const people = list.map((p) => {
    const r = by[p.sid], o = { cls: p.cls, room: e5Room_(p), no: p.no, name: p.name, sid: p.sid, st: r ? r.st : 'none', pw: !!hasPw[p.sid] }, z = e5Sum_(p, r, D); Object.assign(o, { cw: z.cw, pj: z.pj, mid: z.mid, mid0: z.mid0, sum: z.total, outOf: z.outOf, wait2: z.wait, bonus: z.bonus, ed: z.ed, works: z.works.map(kpCell_) }); if (!r) return o;
    o.leaves = r.save.leaves || 0; o.idle = r.save.idle || 0; o.auto = r.save.auto || 0; if (r.st === 'do') { o.did = Object.keys(r.save.m).filter((k) => r.save.m[k] >= 0).length; return o; }
    const s = e5Score_(r); Object.assign(o, { p1: s.p1, p2: s.p2, total: s.total, wait: s.wait, min: Math.round((r.tE - r.t0) / 60000), g: E5_IT.map((x) => s.g[x[0]]) }); if (o.room) full.push({ sum: s.p1 + s.p2, g: o.g });
    E5_X.filter((x) => x.y === 'text' && r.res[x.id] === null).forEach((x) => todo.push({ sid: p.sid, cls: p.cls, no: p.no, id: x.id, t: r.save.w[x.id], v: r.mark[x.id] == null ? null : r.mark[x.id] })); return o;
  });
  const at = Number(PropertiesService.getScriptProperties().getProperty('E5_AT'));
  full.sort((a, b) => b.sum - a.sum); const k = Math.round(full.length * .27), avg = (L, i, m) => { const v = L.map((z) => z.g[i]).filter((z) => z != null); return v.length ? v.reduce((a, z) => a + z, 0) / v.length / m : null; };
  const items = E5_IT.map((x, i) => { const p = avg(full, i, x[2]), hi = k ? avg(full.slice(0, k), i, x[2]) : null, lo = k ? avg(full.slice(-k), i, x[2]) : null; return { n: x[1], full: x[2], p: p, r: full.length >= 10 && hi != null && lo != null ? hi - lo : null }; });
  return { open: S.open, show: S.show, rooms: E5.rooms, max: E5_MAX, days: D.days, works: pxStat_(D, list), at: at ? Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm') : '', url: SpreadsheetApp.getActiveSpreadsheet().getUrl(), kp: kpPack_(X, 'm5'), rt: rtPack_('m5', list), people: people, todo: todo, items: items, text: E5_X.filter((x) => x.y === 'text').map((x) => ({ id: x.id, l: x.l, p: x.p, key: x.key })) };
}
function e5Set(key, s) { exKey_(key); const p = PropertiesService.getScriptProperties(); if (s && Array.isArray(s.open)) p.setProperty('E5_OPEN', JSON.stringify(s.open.filter((r) => E5.rooms.indexOf(r) >= 0))); if (s && 'show' in s) p.setProperty('E5_SHOW', s.show ? '1' : '0'); if (s && (s.days === 7 || s.days === 14)) p.setProperty('E5_DAYS', String(s.days)); return e5Set_(); }
function e5Mark(key, sid, id, v) { exKey_(key); const x = e5B_(sid).X.filter((z) => z.id === id && z.y === 'text')[0], n = Number(v); if (!x || v === null || !(n >= 0 && n <= x.p)) throw new Error('คะแนนไม่ถูกต้อง'); return exLocked_(() => { const row = e5Row_(sid), me = e5Find_(sid); if (!row || row.st !== 'done' || !me) throw new Error('คนนี้ยังไม่ได้ส่ง'); row.mark[id] = Math.round(n * 2) / 2; e5Put_(row, 8, [JSON.stringify(row.mark)]); e5Out_(row, me); return e5Score_(row).total; }); }
function e5Reset(key, sid) { exKey_(key); return exLocked_(() => { const row = e5Row_(sid); if (!row) return 'none'; e5Put_(row, 1, [String(sid) + ' (ยกเลิก ' + Date.now() + ')']); const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(E5_TAB); if (sh) { const v = sh.getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (String(v[i][3]) === String(sid)) sh.deleteRow(i + 1); } return 'ok'; }); }

/* doPost ชุดล่าสุดอยู่ในไฟล์ Extra */
