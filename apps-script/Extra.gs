/* ===== แก้คะแนน · งานเพิ่มนอก Classroom · โบนัส ใช้ทั้ง 3 วิชา =====
   อยู่ล่างสุดของไฟล์ Exams (ต้องเป็นไฟล์สุดท้ายของโปรเจกต์) · วิชา: astro ดาราศาสตร์ ม.4 · phys ฟิสิกส์ ม.4 · m5 โลก ม.5
   แท็บที่ระบบสร้าง: "งานเพิ่ม" "คะแนนงานเพิ่ม" "แก้คะแนน" (เก็บประวัติทุกครั้ง แถวล่างสุดของช่องนั้นคือค่าที่ใช้) "โบนัส"
   กติกา: งานเพิ่มเฉลี่ยรวมกับงานใน Classroom คะแนนเต็มของส่วนนั้นไม่เปลี่ยน (ม.5: งานเพิ่มคือชิ้นงาน แยกเป็น 10 คะแนน) · โบนัสบวกในคะแนนเก็บก่อนกลางภาค ไม่เกินเต็มของส่วนที่ออกแล้ว ไม่ไปเพิ่มคะแนนสอบ
   ดึง Classroom ใหม่ไม่ทับค่าที่แก้ เพราะค่าที่แก้อยู่คนละแท็บ */
const KP_W = 'งานเพิ่ม', KP_S = 'คะแนนงานเพิ่ม', KP_E = 'แก้คะแนน', KP_B = 'โบนัส';
const KP_HEAD = { 'งานเพิ่ม': ['รหัสงาน', 'วิชา', 'งาน', 'คะแนนเต็ม', 'ห้อง', 'กำหนดส่ง', 'นับ / ไม่นับ', 'สถานะ'], 'คะแนนงานเพิ่ม': ['รหัสงาน', 'รหัสนักเรียน', 'ห้อง', 'เลขที่', 'ชื่อ', 'งาน', 'คะแนน'],
  'แก้คะแนน': ['เวลา', 'วิชา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'ช่อง', 'เดิม', 'ใหม่ (ว่าง = คืนค่าเดิม)', 'เหตุผล'], 'โบนัส': ['รหัส', 'เวลา', 'วิชา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'คะแนน', 'เหตุผล', 'สถานะ'] };
const KP_ED = { astro: { ond: 10, cr: 5, mid: 20 }, phys: { rev: 15, mid: 20 }, m5: { cw: 15, pj: 10, mid: 20 } };   // parts that are worked out by the system
SC.labG = 10; delete SC.labI;   // ครู 1 ม.ค. 2570: แล็บแร่มีคะแนนกลุ่มอย่างเดียว 10 คะแนน (แทน 7 + 3 ใน Exam)
const KP_TYPED = { astro: { labG: [SC_TAB, 5, SC.labG] }, phys: { sheet: [PX_SC, 5, PX_MAX.sheet] }, m5: {} };   // parts typed by the teacher: the web page writes into the same cell
function scLab_() {   // replaces the one in Exam: one group score, typed in column E
  const by = {}, bad = []; scVals_(SC_TAB).slice(1).forEach((r) => {
    const sid = scTxt_(r[3]), t = scTxt_(r[4]), n = Number(t); if (!sid) return; const ok = t === '' || (!(r[4] instanceof Date) && isFinite(n) && n >= 0 && n <= SC.labG);
    if (!ok) bad.push(r[0] + ' เลขที่ ' + r[1] + ' · แล็บแร่ "' + t + '" ต้องเป็น 0–' + SC.labG); by[sid] = { g: ok && t !== '' ? n : null, n: t === '' ? scTxt_(r[5]).slice(0, 200) : '' };   // column F: what is missing, shown to the student until the score is in
  }); return { by: by, bad: bad };
}
function labHead_() { try { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SC_TAB), h = 'แล็บแร่ กลุ่ม (เต็ม ' + SC.labG + ')'; if (sh && scTxt_(sh.getRange(1, 5, 1, 1).getValues()[0][0]) !== h) sh.getRange(1, 5, 1, 2).setValues([[h, 'แล็บที่ค้าง (นักเรียนเห็นจนกว่าจะมีคะแนน)']]); } catch (e) {} }
const KP_GONE = 'ลบแล้ว';
const kpNow_ = () => Utilities.formatDate(new Date(), 'Asia/Bangkok', 'd/M HH:mm'), kpNum_ = (v) => { const t = scTxt_(v), n = Number(t); return t === '' || !isFinite(n) ? null : n; };
const kpId_ = () => Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
function kpTab_(name) { const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(name); if (!sh) { sh = ss.insertSheet(name); sh.getRange('A:J').setNumberFormat('@'); sh.getRange(1, 1, 1, KP_HEAD[name].length).setValues([KP_HEAD[name]]); sh.setFrozenRows(1); } return sh; }
function kpAdd_(name, rows) { if (!rows.length) return; const sh = kpTab_(name), at = sh.getLastRow() + 1, r = sh.getRange(at, 1, rows.length, rows[0].length); r.setNumberFormat('@'); r.setValues(rows.map((x) => x.map((v) => String(v == null ? '' : v)))); }
function kpData_() {
  const X = { ed: {}, works: [], sc: {}, bonus: {} };
  scVals_(KP_E).slice(1).forEach((r) => { const k = r[1] + '|' + scTxt_(r[5]) + '|' + r[6], v = kpNum_(r[8]); if (v == null) delete X.ed[k]; else X.ed[k] = { v: v, old: scTxt_(r[7]), why: scTxt_(r[9]), at: scTxt_(r[0]) }; });
  scVals_(KP_W).slice(1).forEach((r) => { if (r[0] && r[7] !== KP_GONE) X.works.push({ id: scTxt_(r[0]), s: String(r[1]), name: scTxt_(r[2]), full: kpNum_(r[3]) || 10, rooms: scRoom_(scTxt_(r[4])), due: scTxt_(r[5]), count: scTxt_(r[6]) !== 'ไม่นับ' }); });
  if (X.works.length) scVals_(KP_S).slice(1).forEach((r) => { X.sc[scTxt_(r[0]) + '|' + scTxt_(r[1])] = kpNum_(r[6]); });
  scVals_(KP_B).slice(1).forEach((r) => { const k = r[2] + '|' + scTxt_(r[6]), v = kpNum_(r[7]); if (r[0] && r[9] !== KP_GONE && v) (X.bonus[k] = X.bonus[k] || []).push({ id: scTxt_(r[0]), p: v, why: scTxt_(r[8]), at: scTxt_(r[1]) }); });
  X.rt = rtAll_(); return X;
}
function kpWorks_(X, s, me) {   // the works the teacher added; no score yet = waiting, never 0 · the test users see every work
  const room = scRoom_(me.cls)[0]; return X.works.filter((w) => w.s === s && (!room || w.rooms.indexOf(room) >= 0)).map((w) => { const v = X.sc[w.id + '|' + me.sid]; return { x: w.id, name: w.name, full: w.full, due: w.due, use: w.count ? 'นับ' : 'ไม่นับ', count: w.count, r: v == null ? null : v / w.full, t: v == null ? 'รอครูลงคะแนน' : v + '/' + w.full }; });
}
function kpFix_(X, s, sid, o) {   // a Classroom work whose score the teacher changed on the site
  const e = X.ed[s + '|' + sid + '|w:' + cgTitle_(o.name)]; if (!e) return o; const full = o.full || 10; o.ed = { old: o.t, why: e.why, at: e.at }; o.r = Math.min(1, e.v / full); o.t = e.v + '/' + full; delete o.k; delete o.late; o.can = false; return o;
}
function kpParts_(X, s, sid, o) {
  o.ed = {}; Object.keys(KP_ED[s]).forEach((k) => { const e = X.ed[s + '|' + sid + '|' + k]; if (e) { o.ed[k] = { old: o[k], why: e.why, at: e.at }; o[k] = Math.min(o.max[k], e.v); } }); o.bl = X.bonus[s + '|' + sid] || []; return o;
}
function kpTotal_(o, max, cw, ex) {   // the bonus fills what is missing in the coursework that is already out
  const ks = cw.concat(ex), inn = ks.filter((k) => o[k] != null), sum = (a, f) => a.reduce((x, k) => x + f(k), 0), c = cw.filter((k) => o[k] != null), pts = sc1_(sum(o.bl || [], (b) => b.p)), room = sum(c, (k) => max[k] - o[k]);
  o.bonus = pts ? { p: pts, used: sc1_(Math.max(0, Math.min(pts, room))), list: o.bl } : null; o.total = sc1_(sum(inn, (k) => o[k]) + (o.bonus ? o.bonus.used : 0)); o.outOf = sum(inn, (k) => max[k]); o.full = sum(ks, (k) => max[k]); o.wait = ks.length - inn.length; return o;
}
function kpHide_(s) { s.bl = []; s.ed = {}; s.works.forEach((w) => { delete w.ed; if (!w.k) { w.t = w.x ? (w.r != null ? 'ครูได้รับแล้ว ✓' : '') : w.r > 0 || /^(ส่ง|ครู)/.test(w.t) ? 'ส่งแล้ว ✓' : ''; delete w.late; } w.r = null; }); return s; }   // before the scores are announced
const kpCell_ = (w) => ({ n: w.name, t: w.t, r: w.r, full: w.full || 10, x: w.x, k: w.k, ed: w.ed, c: w.count ? 1 : 0 });
function kpPack_(X, s) {
  const sc = {}, by = {}; X.works.filter((w) => w.s === s).forEach((w) => { sc[w.id] = {}; }); Object.keys(X.sc).forEach((k) => { const p = k.split('|'); if (sc[p[0]] && X.sc[k] != null) sc[p[0]][p[1]] = X.sc[k]; });
  Object.keys(X.bonus).forEach((k) => { const p = k.split('|'); if (p[0] === s) X.bonus[k].forEach((b) => { const g = by[b.id] = by[b.id] || { id: b.id, p: b.p, why: b.why, at: b.at, sids: [] }; g.sids.push(p[1]); }); });
  return { ac: acWait_(s), am: amPack_(s), gd: gdAll_()[s], works: X.works.filter((w) => w.s === s).map((w) => Object.assign({ sc: sc[w.id] }, w)), bonus: Object.keys(by).map((k) => by[k]).reverse() };
}

/* ---------- คำสั่งของครู ---------- */
function kpWho_(s) { const by = {}; if (!KP_ED[s]) throw new Error('ไม่รู้จักวิชานี้'); (s === 'm5' ? e5List_() : getRoster_().filter((p) => s === 'astro' || pxRoom_(p) || p.cls === TEST_CLASS)).forEach((p) => { if (p.sid) by[p.sid] = p; }); return by; }
function kpVal_(v, max) { if (v === null || v === '' || v === undefined) return null; const n = Math.round(Number(v) * 100) / 100; if (!isFinite(n) || n < 0 || n > max) throw new Error('คะแนนต้องเป็น 0–' + max); return n; }
function kpTyped_(s, k, vals) {   // { sid: score | null } into the teacher's own tab
  const T = KP_TYPED[s][k]; if (s === 'astro') scTabs_(); else pxTab_(); const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(T[0]), v = sh.getDataRange().getValues(), old = {}; let a = 1e9, b = 0;
  v.forEach((r, i) => { const sid = scTxt_(r[3]); if (i && sid in vals) { old[sid] = scTxt_(r[T[1] - 1]); r[T[1] - 1] = vals[sid] == null ? '' : vals[sid]; a = Math.min(a, i); b = Math.max(b, i); } });
  if (b) sh.getRange(a + 1, T[1], b - a + 1, 1).setValues(v.slice(a, b + 1).map((r) => [r[T[1] - 1] == null ? '' : r[T[1] - 1]])); return old;
}
function kpEdit(key, d) {   // { s, sid, k: part | 'w:work name', full, v: score | null (= back to the original), was, why }
  exKey_(key); const p = kpWho_(d.s)[String(d.sid)]; if (!p) throw new Error('ไม่พบนักเรียน'); let k = String(d.k), T = KP_TYPED[d.s][k], max;
  if (T) max = T[2]; else if (k.slice(0, 2) === 'w:') { max = Number(d.full) || 10; k = 'w:' + cgTitle_(k.slice(2)); } else { max = KP_ED[d.s][k]; if (!max) throw new Error('แก้ช่องนี้ไม่ได้'); }
  const v = kpVal_(d.v, max); return exLocked_(() => { let was = d.was; if (T) { const o = {}; o[p.sid] = v; was = kpTyped_(d.s, k, o)[p.sid]; } kpAdd_(KP_E, [[kpNow_(), d.s, p.cls, p.no, p.name, p.sid, k, was, v, String(d.why || '').slice(0, 120)]]); return 'ok'; });
}
function kpWork(key, d) {   // new, change or remove one added work
  exKey_(key); const X = kpData_(), name = String(d.name || '').replace(/\s+/g, ' ').trim().slice(0, 80), full = Number(d.full), rooms = (d.rooms || []).filter((r) => scRoom_(r)[0] === r), old = d.id && X.works.filter((w) => w.id === d.id)[0];
  if (d.id && !old) throw new Error('ไม่พบงานนี้'); if (!KP_ED[d.s]) throw new Error('ไม่รู้จักวิชานี้');
  if (!d.del) { if (!name) throw new Error('ใส่ชื่องาน'); if (!(full > 0 && full <= 100)) throw new Error('คะแนนเต็มต้องเป็น 1–100'); if (!rooms.length) throw new Error('เลือกห้องอย่างน้อย 1 ห้อง'); if (old && Object.keys(X.sc).some((k) => k.split('|')[0] === d.id && X.sc[k] > full)) throw new Error('มีคนได้คะแนนมากกว่า ' + full + ' แก้คะแนนก่อน'); }
  return exLocked_(() => {
    const id = old ? old.id : 'w' + kpId_(), row = d.del ? [id, old.s, old.name, old.full, old.rooms.join(', '), old.due, old.count ? 'นับ' : 'ไม่นับ', KP_GONE] : [id, d.s, name, full, rooms.join(', '), String(d.due || '').slice(0, 12), d.count === false ? 'ไม่นับ' : 'นับ', 'ใช้อยู่'];
    if (!old) kpAdd_(KP_W, [row]); else { const sh = kpTab_(KP_W), v = sh.getDataRange().getValues(); v.forEach((r, i) => { if (i && scTxt_(r[0]) === id) sh.getRange(i + 1, 1, 1, 8).setValues([row.map(String)]); }); } return id;
  });
}
function kpFill(key, d) {   // { s, id: added work | labG | sheet, vals: { sid: score | null } } only the cells that changed
  exKey_(key); if (d.id === 'labG') labHead_(); const who = kpWho_(d.s), T = KP_TYPED[d.s][d.id], w = T ? null : kpData_().works.filter((x) => x.id === d.id && x.s === d.s)[0]; if (!T && !w) throw new Error('ไม่พบงานนี้');
  const vals = {}; Object.keys(d.vals || {}).forEach((sid) => { if (who[sid]) vals[sid] = kpVal_(d.vals[sid], T ? T[2] : w.full); }); const ids = Object.keys(vals); if (!ids.length) return 0;
  return exLocked_(() => {
    if (T) { const old = kpTyped_(d.s, d.id, vals), t = kpNow_(); kpAdd_(KP_E, ids.map((sid) => [t, d.s, who[sid].cls, who[sid].no, who[sid].name, sid, d.id, old[sid], vals[sid], 'กรอกทั้งห้อง'])); return ids.length; }
    const sh = kpTab_(KP_S), v = sh.getDataRange().getValues(), at = {}; v.forEach((r, i) => { if (i && scTxt_(r[0]) === w.id) at[scTxt_(r[1])] = i; });
    const hit = ids.filter((sid) => at[sid]); if (hit.length) { let a = 1e9, b = 0; hit.forEach((sid) => { v[at[sid]][6] = vals[sid] == null ? '' : String(vals[sid]); a = Math.min(a, at[sid]); b = Math.max(b, at[sid]); }); sh.getRange(a + 1, 7, b - a + 1, 1).setValues(v.slice(a, b + 1).map((r) => [String(r[6] == null ? '' : r[6])])); }
    kpAdd_(KP_S, ids.filter((sid) => !at[sid]).map((sid) => [w.id, sid, who[sid].cls, who[sid].no, who[sid].name, w.name, vals[sid]])); return ids.length;
  });
}
function kpBonus(key, d) {   // { s, sids, p, why }
  exKey_(key); const who = kpWho_(d.s), L = (d.sids || []).map(String).filter((x, i, a) => who[x] && a.indexOf(x) === i), p = Math.round(Number(d.p) * 10) / 10; if (!L.length) throw new Error('เลือกนักเรียนก่อน'); if (!(p > 0 && p <= 25)) throw new Error('โบนัสต้องเป็น 0.1–25');
  return exLocked_(() => { const id = 'b' + kpId_(), t = kpNow_(), why = String(d.why || '').replace(/\s+/g, ' ').trim().slice(0, 80); kpAdd_(KP_B, L.map((sid) => [id, t, d.s, who[sid].cls, who[sid].no, who[sid].name, sid, p, why, 'ใช้อยู่'])); return id; });
}
function kpBonusDel(key, d) {   // { id, sid? } a whole entry, or one student of it
  exKey_(key); return exLocked_(() => { const sh = kpTab_(KP_B), v = sh.getDataRange().getValues(); let n = 0; v.forEach((r, i) => { if (i && scTxt_(r[0]) === d.id && r[9] !== KP_GONE && (!d.sid || scTxt_(r[6]) === String(d.sid))) { v[i][9] = KP_GONE; n++; } }); if (n) sh.getRange(2, 10, v.length - 1, 1).setValues(v.slice(1).map((r) => [r[9]])); return n; });
}
function kpUse(key, d) { exKey_(key); const Z = { phys: PX_Z, m5: E5_Z }[d.s]; if (!Z) throw new Error('ไม่รู้จักวิชานี้'); return exLocked_(() => pxUse_(Z, String(d.room), String(d.name), !!d.use)); }   // count a Classroom work or not

/* ---------- ยืนยันอีเมล Classroom หลังเข้าสู่ระบบ: ทุกครั้งที่ครูดึงคะแนน ระบบจดว่าบัญชีไหนเป็นของใคร แล้วถามเจ้าตัวครั้งเดียว · นักเรียนเห็นเฉพาะของตัวเองแบบปิดบางตัว ---------- */
const AM_TAB = 'บัญชีที่ระบบจับคู่', AM_OK = 'ยืนยันบัญชี Classroom', AM_ST = { yes: 'ใช่', no: 'ไม่ใช่', none: 'ยังไม่ได้เข้าห้องเรียน', other: 'แจ้งอีเมลเอง' };
KP_HEAD[AM_TAB] = ['รหัสนักเรียน', 'ห้อง', 'เลขที่', 'ชื่อ', 'อีเมล']; KP_HEAD[AM_OK] = ['เวลา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'คำตอบ', 'อีเมลที่ถาม'];
let ACC_ = null;   // filled while a pull is running
function cgMatch_(people, accounts, mailTo) {   // replaces the one in ClassroomScore: same rules, and remembers who owns which account
  const of = {}, left = [], byName = {}, inRoom = {}; people.forEach((p) => { const k = cgNorm_(p.name); byName[k] = k in byName ? null : p; inRoom[p.sid] = p; });
  accounts.forEach((a) => {
    let sid = mailTo[a.mail]; if (sid && !inRoom[sid]) sid = null;
    if (!sid) { const h = people.filter((p) => p.sid.length >= 5 && a.mail.split('@')[0].indexOf(p.sid) >= 0); if (h.length === 1) sid = h[0].sid; }
    if (!sid && byName[cgNorm_(a.name)]) sid = byName[cgNorm_(a.name)].sid;
    if (sid) { of[a.id] = sid; if (ACC_ && a.mail) ACC_[a.mail] = inRoom[sid]; } else left.push(a);
  });
  left.forEach((a) => {
    const n = cgNorm_(a.name), f = cgNorm_(String(a.name || '').trim().split(/\s+/)[0]); let c = people.filter((p) => n.length > 3 && cgDist_(n, cgNorm_(p.name)) <= 2);
    if (c.length !== 1) c = people.filter((p) => f.length > 2 && cgNorm_(p.name.trim().split(/\s+/)[0]) === f); a.guess = c.length === 1 ? c[0].sid + ' ' + c[0].name : '';
  });
  return { of: of, left: left };
}
function amPull_(key, f) {
  exKey_(key); ACC_ = {}; const res = f(); try {
    const who = {}, by = {}; getRoster_(true).concat(e5List_(true)).forEach((p) => { if (p.sid) who[p.sid] = p; });
    const put = (sid, m) => { Object.keys(by).forEach((k) => { by[k] = by[k].filter((x) => x !== m); }); (by[sid] = by[sid] || []).push(m); };   // one address belongs to one student: the newest match wins
    scVals_(AM_TAB).slice(1).forEach((r) => cgMails_(r[4]).forEach((m) => { if (who[scTxt_(r[0])]) put(scTxt_(r[0]), m); })); Object.keys(ACC_).forEach((m) => put(ACC_[m].sid, m));
    const rows = Object.keys(by).filter((k) => by[k].length).map((k) => [k, who[k].cls, who[k].no, who[k].name, by[k].join(', ')].map(String));
    if (rows.length) exLocked_(() => { const sh = kpTab_(AM_TAB); sh.clearContents(); sh.getRange(1, 1, 1, 5).setValues([KP_HEAD[AM_TAB]]); sh.getRange(2, 1, rows.length, 5).setNumberFormat('@'); sh.getRange(2, 1, rows.length, 5).setValues(rows); });
  } catch (e) {} ACC_ = null; return res;
}
function scorePull(key) { exKey_(key); labHead_(); return amPull_(key, () => cgRun_(new Date())); }
const amHide_ = (m) => { const p = m.split('@'), n = p[0]; return (n.length < 5 ? n[0] + '•••' : n.slice(0, 2) + '•••' + n.slice(-2)) + '@' + p[1]; };
function amRead_() { const by = {}, ok = {}, rooms = {}; scVals_(AM_TAB).slice(1).forEach((r) => { by[scTxt_(r[0])] = cgMails_(r[4]); rooms[scTxt_(r[1])] = 1; }); scVals_(AM_OK).slice(1).forEach((r) => { ok[scTxt_(r[4])] = { a: scTxt_(r[5]), mail: scTxt_(r[6]), at: scTxt_(r[0]) }; }); return { by: by, ok: ok, rooms: rooms, any: Object.keys(by).length > 0 }; }
function amMine_(me, ac) {   // what the page after login should ask; nothing is asked before the teacher has pulled once
  const A = amRead_(), m = A.by[me.sid] || [], k = A.ok[me.sid], test = /^ทดสอบ/.test(me.cls); if (!A.rooms[me.cls] && !test) return null; const wait = ac && ac.st === 'wait', refused = ac && ac.st === 'no';
  const done = k && (k.a === AM_ST.yes || (k.a === AM_ST.none && !m.length) || (k.a !== AM_ST.yes && !refused && (wait || (ac && ac.st === 'ok')))) || wait; return { need: !done, mails: m.map(amHide_), ans: k ? k.a : '', refused: refused ? ac.mail : '' };
}
function amSay(sid, token, a) {   // a = yes | no | none
  let me = null; try { me = e5Me_(sid, token); } catch (e) {} if (!me) me = who_(sid, token); if (!me) throw new Error('SESSION'); if (!AM_ST[a]) throw new Error('คำตอบไม่ถูกต้อง');
  return exLocked_(() => { const m = (amRead_().by[me.sid] || []); if (a === 'yes' && !m.length) throw new Error('ยังไม่มีอีเมลให้ยืนยัน'); const row = [kpNow_(), me.cls, me.no, me.name, me.sid, AM_ST[a], m.join(', ')].map(String), v = scVals_(AM_OK); let at = 0; v.forEach((r, i) => { if (i && scTxt_(r[4]) === me.sid) at = i + 1; }); if (at) kpTab_(AM_OK).getRange(at, 1, 1, 7).setValues([row]); else kpAdd_(AM_OK, [row]); try { cache_().remove('t|' + AM_OK); } catch (e) {} return 'ok'; });
}
function amPack_(s) { const A = amRead_(), o = {}; (s === 'm5' ? e5List_() : getRoster_()).forEach((p) => { const k = A.ok[p.sid], m = A.by[p.sid]; if (m || k) o[p.sid] = [m ? m.join(', ') : '', k ? k.a : '']; }); return { any: A.any, by: o }; }

/* ---------- นักเรียนแจ้งอีเมลที่ใช้ใน Classroom · ครูกดอนุมัติก่อนจึงจับคู่ ไม่บอกนักเรียนว่ามีอีเมลของใครบ้าง ---------- */
const AC_TAB = 'แจ้งอีเมล Classroom', AC_ST = { wait: 'รออนุมัติ', ok: 'อนุมัติ', no: 'ไม่ใช่' }; KP_HEAD[AC_TAB] = ['เวลา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'อีเมล', 'สถานะ'];
function acRows_() { return scVals_(AC_TAB).slice(1).map((r, i) => ({ i: i + 2, at: scTxt_(r[0]), cls: scTxt_(r[1]), no: scTxt_(r[2]), name: scTxt_(r[3]), sid: scTxt_(r[4]), mail: scTxt_(r[5]), st: scTxt_(r[6]) })); }
function acMine_(sid) { const L = acRows_().filter((r) => r.sid === String(sid)), x = L[L.length - 1]; return x ? { mail: x.mail, st: x.st === AC_ST.wait ? 'wait' : x.st === AC_ST.ok ? 'ok' : 'no' } : null; }
function acFix_(m5) { return m5 ? E5_Z.fix : CG_FIX; }
function acWait_(s) {   // for the teacher: who asked, and whether that address really is a student account without an owner in that room
  const m5 = s === 'm5', by = {}; scVals_(acFix_(m5)).slice(1).forEach((r) => { cgMails_(r[2]).forEach((m) => { by[m] = { room: scRoom_(scTxt_(r[0]))[0], name: scTxt_(r[1]), sid: scTxt_(r[4]) }; }); });
  return acRows_().filter((r) => r.st === AC_ST.wait && /5/.test(r.cls.split('/')[0]) === m5).map((r) => { const a = by[r.mail]; return { sid: r.sid, cls: r.cls, no: r.no, name: r.name, mail: r.mail, at: r.at, f: !a ? 'none' : a.sid && a.sid !== r.sid ? 'dup' : a.room !== scRoom_(r.cls)[0] ? 'room' : 'ok', acc: a ? a.name : '' }; });
}
function acAsk(sid, token, mail) {
  let me = null; try { me = e5Me_(sid, token); } catch (e) {} if (!me) me = who_(sid, token); if (!me) throw new Error('SESSION');
  mail = String(mail || '').trim().toLowerCase(); if (mail.length > 80 || !/^[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(mail)) throw new Error('อีเมลไม่ถูกต้อง ตรวจตัวสะกดอีกครั้ง');
  return exLocked_(() => { const L = acRows_().filter((r) => r.sid === me.sid), w = L.filter((r) => r.st === AC_ST.wait)[0]; if (L.some((r) => r.mail === mail && r.st === AC_ST.ok)) throw new Error('อีเมลนี้ครูอนุมัติแล้ว'); if (L.length > 9 && !w) throw new Error('แจ้งหลายครั้งแล้ว บอกครูโดยตรง');
    const row = [kpNow_(), me.cls, me.no, me.name, me.sid, mail, AC_ST.wait]; if (w) kpTab_(AC_TAB).getRange(w.i, 1, 1, 7).setValues([row.map(String)]); else kpAdd_(AC_TAB, [row]); return acMine_(me.sid); });
}
function acDo(key, d) {   // { sid, mail, ok }: yes = the address is written into the same tab the teacher fills by hand, and counts at the next pull
  exKey_(key); return exLocked_(() => {
    const r = acRows_().filter((x) => x.sid === String(d.sid) && x.mail === String(d.mail) && x.st === AC_ST.wait)[0]; if (!r) throw new Error('ไม่พบคำขอนี้ ลองรีเฟรช');
    if (d.ok) {
      const m5 = /5/.test(r.cls.split('/')[0]), name = acFix_(m5), ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(name); if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, 5).setValues([['ห้อง', 'ชื่อใน Classroom', 'อีเมล', 'น่าจะเป็น', 'รหัสนักเรียน (ครูใส่ช่องนี้)']]); }
      const v = sh.getDataRange().getValues(); let at = 0; v.forEach((x, i) => { if (i && cgMails_(x[2]).indexOf(r.mail) >= 0) at = i + 1; });
      if (at) { const o = scTxt_(v[at - 1][4]); if (o && o !== r.sid) throw new Error('อีเมลนี้เป็นของรหัส ' + o + ' อยู่แล้ว'); sh.getRange(at, 5, 1, 1).setValues([[r.sid]]); } else sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([[r.cls, 'นักเรียนแจ้งเอง', r.mail, r.name, r.sid]]);
    }
    kpTab_(AC_TAB).getRange(r.i, 7, 1, 1).setValues([[d.ok ? AC_ST.ok : AC_ST.no]]); return 'ok';
  });
}

/* ---------- แนวข้อสอบ: ครูแก้ในหน้าเว็บ เปิดปิดทีละวิชา (ฉบับร่างอยู่ใน GuideBank ซึ่งไม่ขึ้น GitHub) ---------- */
const GD_TAB = 'แนวข้อสอบ'; KP_HEAD[GD_TAB] = ['วิชา', 'เปิดให้นักเรียนเห็น', 'ข้อความ'];
function gdAll_() { const o = {}; ['astro', 'phys', 'm5'].forEach((s) => { o[s] = { show: false, text: (typeof GD_BANK === 'undefined' ? {} : GD_BANK)[s] || '' }; }); scVals_(GD_TAB).slice(1).forEach((r) => { if (o[r[0]]) o[r[0]] = { show: scTxt_(r[1]) === 'เปิด', text: String(r[2] || '') || o[r[0]].text }; }); return o; }
function gdFor_(s, me) { const g = gdAll_()[s], test = me.cls === TEST_CLASS || me.cls === E5_TEST; return g.show || test ? { text: test ? g.text : gdCut_(g.text, me.cls), draft: !g.show } : null; }
function gdCut_(t, cls) {   // '[ห้อง 4/1]' up to the next '[...]' goes to that room only, so other rooms' parts never leave the server
  const my = (String(cls).match(/\d+\/\d+/) || [''])[0]; let on = true;
  return String(t).split('\n').filter((l) => { const m = l.trim().match(/^\[(.*)\]$/); if (!m) return on; const r = m[1].match(/\d+\/\d+/g); on = !r || r.indexOf(my) >= 0; return false; }).join('\n');
}
function gdSet(key, d) {
  exKey_(key); const A = gdAll_(); if (!A[d.s]) throw new Error('ไม่รู้จักวิชานี้'); const g = { show: 'show' in d ? !!d.show : A[d.s].show, text: 'text' in d ? String(d.text || '').slice(0, 6000) : A[d.s].text };
  return exLocked_(() => { const sh = kpTab_(GD_TAB), v = sh.getDataRange().getValues(), row = [d.s, g.show ? 'เปิด' : 'ปิด', g.text]; let at = 0; v.forEach((r, i) => { if (i && r[0] === d.s) at = i + 1; }); if (at) sh.getRange(at, 1, 1, 3).setValues([row]); else kpAdd_(GD_TAB, [row]); return g; });
}

/* ---------- ฟิสิกส์: ลองเขียนบนจอก่อนสอบ แล้วรีวิว (ไม่มีข้อสอบ ไม่มีคะแนน ส่งซ้ำได้ เก็บครั้งล่าสุด) ---------- */
const TRY_TAB = 'รีวิวลองเขียน'; KP_HEAD[TRY_TAB] = ['เวลา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'เขียนลื่น (1-5)', 'อ่านออก (1-5)', 'กระดาษทด (1-5)', 'เขียนด้วย', 'ปัญหา', 'อยากให้ปรับ', 'เครื่อง', 'ภาพต่อวินาทีขณะเขียน', 'ไฟล์ลายมือ'];
const TRY_BAD = ['เส้นขาด', 'เส้นมาช้า', 'มือโดนจอแล้วเป็นรอย', 'เลื่อนกระดาษยาก', 'ลบหรือย้อนยาก', 'ปุ่มเล็กหรือหาไม่เจอ', 'จอเล็กไป'];
function tryRow_(sid) { const v = scVals_(TRY_TAB); for (let i = v.length - 1; i > 0; i--) if (scTxt_(v[i][4]) === String(sid)) return { i: i + 1, r: v[i] }; return null; }
function physTry(d) {
  const me = pxMe_(d && d.sid, d && d.token), n = (x) => { const v = Math.round(Number(x)); if (!(v >= 1 && v <= 5)) throw new Error('ให้คะแนนให้ครบทุกข้อ'); return v; }, a = [n(d.a), n(d.b), n(d.c)], w = Math.max(200, Math.min(1000, Math.round(Number(d.w)) || 400)), M = pxDraw_(d.s, w); if (!M.S.length) throw new Error('ลองเขียนในช่องคำตอบก่อนส่ง');
  const old = tryRow_(me.sid); let id = old ? scTxt_(old.r[13]) : ''; try { if (id) { try { DriveApp.getFileById(id).setContent(M.svg); } catch (e) { id = ''; } } if (!id) id = pxDir_('ลองเขียน').createFile('ลองเขียน_' + (pxRoom_(me) || me.cls).replace('/', '-') + '_' + me.no + '.svg', M.svg, 'image/svg+xml').getId(); } catch (e) { id = ''; }
  const row = [kpNow_(), me.cls, me.no, me.name, me.sid].concat(a, [d.pen ? 'ปากกา' : 'นิ้ว', TRY_BAD.filter((x, i) => (d.bad || []).indexOf(i) >= 0).join(', '), String(d.say || '').slice(0, 300), String(d.dev || '').slice(0, 60), Math.round(Number(d.fps)) || '', id]);
  return exLocked_(() => { const o = tryRow_(me.sid), sh = kpTab_(TRY_TAB); if (o) { const g = sh.getRange(o.i, 1, 1, row.length); g.setNumberFormat('@'); g.setValues([row.map(String)]); } else { if (sh.getLastRow() < 2) sh.getRange('A:N').setNumberFormat('@'); kpAdd_(TRY_TAB, [row]); } return id ? 'ok' : 'nofile'; });
}
function physTryList(key) { exKey_(key); return { bad: TRY_BAD, L: scVals_(TRY_TAB).slice(1).map((r) => ({ at: scTxt_(r[0]), cls: scTxt_(r[1]), no: scTxt_(r[2]), name: scTxt_(r[3]), sid: scTxt_(r[4]), s: [kpNum_(r[5]), kpNum_(r[6]), kpNum_(r[7])], pen: scTxt_(r[8]), bad: scTxt_(r[9]), say: scTxt_(r[10]), dev: scTxt_(r[11]), fps: kpNum_(r[12]), f: scTxt_(r[13]) ? 1 : 0 })) }; }
function physTryView(key, sid) { exKey_(key); const o = tryRow_(sid); return o ? pxSvg_(scTxt_(o.r[13])) : null; }

/* ---------- ซ่อมคะแนนบทเรียนออนดีมานด์ · เปิดตลอด วันละ 1 ครั้ง ผ่านแล้วได้ 5/10 ไม่มีลดคะแนน · คำถามอยู่ใน FixBank.gs ---------- */
const FX_TAB = 'ซ่อมออนดีมานด์', FX = { n: 20, pass: 10, min: 40 }, FX_ST = { go: 'กำลังทำ', ok: 'ผ่าน', no: 'ยังไม่ผ่าน', off: 'ครูให้ทำใหม่' };
KP_HEAD[FX_TAB] = ['เริ่ม', 'วันที่', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'คะแนน (20)', 'ผล', 'ใช้เวลา (นาที)', 'ออกจากหน้า (ครั้ง)', 'ส่งอัตโนมัติ', 'ระบบ: เริ่ม', 'ระบบ: ข้อสอบ', 'ระบบ: คำตอบ'];
const fxDay_ = () => Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd'), fxOpen_ = () => PropertiesService.getScriptProperties().getProperty('FX_OFF') !== '1';
function fxRows_() { return scVals_(FX_TAB).slice(1).map((r, i) => ({ i: i + 2, at: scTxt_(r[0]), day: scTxt_(r[1]), cls: scTxt_(r[2]), no: scTxt_(r[3]), name: scTxt_(r[4]), sid: scTxt_(r[5]), pt: kpNum_(r[6]), st: scTxt_(r[7]), leaves: kpNum_(r[9]) || 0, t0: Number(r[11]), paper: r[12], save: r[13] })); }
const fxSave_ = (r) => { try { return JSON.parse(r.save); } catch (e) { return { m: {}, rev: 0, leaves: 0, auto: 0 }; } }, fxLate_ = (r) => r.st === FX_ST.go && Date.now() > r.t0 + (FX.min + 10) * 60000;
function fxSum_(L) { const d = L.filter((r) => r.st === FX_ST.ok || r.st === FX_ST.no), x = d[d.length - 1], t = fxDay_(); return { n: d.length, last: x ? x.pt : null, at: x ? x.at : '', best: d.length ? Math.max.apply(null, d.map((r) => r.pt)) : null, pass: d.some((r) => r.st === FX_ST.ok), today: L.some((r) => r.day === t && r.st !== FX_ST.off), go: L.some((r) => r.st === FX_ST.go), leaves: d.reduce((a, r) => a + r.leaves, 0) }; }
function fxAll_(rows) { const by = {}, o = {}; (rows || fxRows_()).forEach((r) => { (by[r.sid] = by[r.sid] || []).push(r); }); Object.keys(by).forEach((k) => { o[k] = fxSum_(by[k]); }); return o; }
function fxMarks_(r, save) { const z = FX_BANK.map(() => [0, 0]); let pt = 0; JSON.parse(r.paper).forEach((q, k) => { const ok = q[2][save.m[k]] === 0 ? 1 : 0; z[q[0]][1]++; z[q[0]][0] += ok; pt += ok; }); return { pt: pt, z: z }; }
function fxEnd_(r, save, t) { const m = fxMarks_(r, save), sh = kpTab_(FX_TAB); sh.getRange(r.i, 7, 1, 5).setValues([[m.pt, m.pt >= FX.pass ? FX_ST.ok : FX_ST.no, Math.max(1, Math.round((t - r.t0) / 60000)), save.leaves || 0, save.auto ? 'ใช่' : ''].map(String)]); sh.getRange(r.i, 14, 1, 1).setValues([[JSON.stringify(save)]]); return { pt: m.pt, pass: m.pt >= FX.pass, z: m.z }; }
function fxTidy_(rows, sid) { const L = rows.filter((r) => fxLate_(r) && (!sid || r.sid === String(sid))); if (!L.length) return rows; exLocked_(() => fxRows_().filter((r) => fxLate_(r) && (!sid || r.sid === String(sid))).forEach((r) => fxEnd_(r, fxSave_(r), r.t0 + FX.min * 60000))); return fxRows_(); }   // a paper left open is closed with the answers that were saved
function fxClean_(d) { const m = {}; Object.keys((d && d.m) || {}).forEach((k) => { const v = Number(d.m[k]); if (Number(k) >= 0 && Number(k) < FX.n && v >= 0 && v < 4) m[Number(k)] = v; }); const n = (v) => Math.max(0, Math.min(99, Math.round(Number(v)) || 0)); return { m: m, rev: Math.round(Number(d && d.rev)) || 0, leaves: n(d && d.leaves), auto: d && d.auto ? 1 : 0 }; }
const fxNewer_ = (a, b) => { const x = (b.rev || 0) >= (a.rev || 0) ? b : a; return { m: x.m, rev: x.rev || 0, leaves: Math.max(a.leaves || 0, b.leaves || 0), auto: a.auto || b.auto ? 1 : 0 }; };
function fxRaw_(L) { return { left: COURSE.filter((c) => !(L[c.id] && L[c.id].pass)).length, ond: sc1_(COURSE.reduce((a, c) => a + (L[c.id] ? L[c.id].net : 0), 0) / (COURSE.length * 10) * SC.ond) }; }
function fxState_(me, prog, X, all) {   // what the student may do now
  const r = fxRaw_(prog), e = X.ed['astro|' + me.sid + '|ond'], f = all[me.sid] || fxSum_([]), test = me.cls === TEST_CLASS, low = (e ? e.v : r.ond) < SC_PASS.ond; return { open: fxOpen_() || test, left: test ? 0 : r.left, need: test || (!f.pass && !r.left && low), low: low, pass: f.pass, n: f.n, best: f.best, last: f.last, today: f.today && !test && !f.go, go: f.go, test: test, min: FX.min, full: FX.n, to: FX.pass };
}
function fxInfo(sid, token) { const me = who_(sid, token); if (!me) throw new Error('SESSION'); const rows = fxTidy_(fxRows_(), me.sid), o = fxState_(me, myProgress(sid, token), kpData_(), fxAll_(rows)), d = rows.filter((r) => r.sid === me.sid && (r.st === FX_ST.ok || r.st === FX_ST.no)).pop(); if (d) o.res = Object.assign({ at: d.at, names: COURSE.map((c) => c.title) }, fxMarks_(d, fxSave_(d))); return o; }
function fxGive_(r) { return { id: r.t0, left: r.t0 + FX.min * 60000 - Date.now(), save: fxSave_(r), q: JSON.parse(r.paper).map((x) => ({ t: FX_BANK[x[0]][x[1]].t, o: x[2].map((i) => FX_BANK[x[0]][x[1]].o[i]) })) }; }   // no answers and no lesson numbers leave the server
function fxStart(sid, token) {
  const me = who_(sid, token); if (!me) throw new Error('SESSION'); const rows = fxTidy_(fxRows_(), me.sid), mine = (L) => L.filter((r) => r.sid === me.sid), go = mine(rows).filter((r) => r.st === FX_ST.go).pop(); if (go) return fxGive_(go);
  const s = fxState_(me, myProgress(sid, token), kpData_(), fxAll_(rows)); if (!s.open) throw new Error('CLOSED'); if (!s.need) throw new Error(s.left ? 'ทำบทเรียนให้ผ่านครบ 8 ด่านก่อน' : 'ไม่ต้องซ่อม คะแนนบทเรียนถึงเกณฑ์แล้ว'); if (s.today) throw new Error('วันนี้ทำไปแล้ว พรุ่งนี้ทำได้อีก');
  const last = mine(rows).pop(), seen = {}; if (last) JSON.parse(last.paper).forEach((q) => { seen[q[0] + '-' + q[1]] = 1; });   // nothing from the previous round
  const more = exMix_(FX_BANK.map((x, i) => i)).slice(0, FX.n - FX_BANK.length * 2), Q = []; FX_BANK.forEach((B, l) => { exMix_(B.map((x, i) => i).filter((i) => !seen[l + '-' + i])).slice(0, more.indexOf(l) >= 0 ? 3 : 2).forEach((i) => Q.push([l, i, exMix_([0, 1, 2, 3])])); });
  return exLocked_(() => { const L = mine(fxRows_()), g = L.filter((r) => r.st === FX_ST.go).pop(); if (g) return fxGive_(g); if (!s.test && fxSum_(L).today) throw new Error('วันนี้ทำไปแล้ว พรุ่งนี้ทำได้อีก'); kpAdd_(FX_TAB, [[kpNow_(), fxDay_(), me.cls, me.no, me.name, me.sid, '', FX_ST.go, '', '', '', Date.now(), JSON.stringify(exMix_(Q)), '']]); return fxGive_(mine(fxRows_()).pop()); });
}
function fxMine_(d) { const me = who_(d && d.sid, d && d.token); if (!me) throw new Error('SESSION'); return fxRows_().filter((r) => r.sid === me.sid && r.t0 === Number(d.id))[0]; }
function fxSave(d) { const r = fxMine_(d); if (!r || r.st !== FX_ST.go) return 'closed'; kpTab_(FX_TAB).getRange(r.i, 14, 1, 1).setValues([[JSON.stringify(fxNewer_(fxSave_(r), fxClean_(d)))]]); return 'ok'; }
function fxSubmit(d) { return exLocked_(() => { const r = fxMine_(d); if (!r) throw new Error('ไม่พบแบบทดสอบนี้'); if (r.st === FX_ST.go) fxEnd_(r, fxNewer_(fxSave_(r), fxClean_(d)), Date.now()); return 'ok'; }); }
function fxSet(key, d) { exKey_(key); PropertiesService.getScriptProperties().setProperty('FX_OFF', d && d.open ? '0' : '1'); return { open: fxOpen_() }; }
function fxReset(key, sid) { exKey_(key); return exLocked_(() => { const t = fxDay_(), L = fxRows_().filter((r) => r.sid === String(sid) && r.day === t && r.st !== FX_ST.off); if (!L.length) throw new Error('วันนี้ยังไม่ได้ทำ เข้าทำได้เลย'); L.forEach((r) => kpTab_(FX_TAB).getRange(r.i, 8, 1, 1).setValues([[FX_ST.off]])); return 'ok'; }); }

/* ---------- ดาราศาสตร์: คะแนนรวม (ย้ายมาจากไฟล์ Score และ ClassroomPull) ---------- */
function scOne_(L, exam, lab, works, X, sid) {   // exam = { st, total }; null = not entered yet, never counted as 0
  const got = COURSE.reduce((a, c) => a + (L[c.id] ? L[c.id].net : 0), 0), left = COURSE.filter((c) => !(L[c.id] && L[c.id].pass)).length;
  const cnt = works.filter((w) => w.count), did = cnt.filter((w) => w.r != null), o = { max: SC, ondLeft: left, crDid: did.length, crAll: cnt.length };
  o.ond = sc1_(got / (COURSE.length * 10) * SC.ond);
  const f = X.fx && X.fx[sid]; if (!left && o.ond < SC_PASS.ond) { if (f && f.pass) { o.up = o.ond; o.ond = SC_PASS.ond; } else o.need = 1; }   // the remedial test lifts the lessons to half, never higher
  o.cr = did.length ? sc1_(did.reduce((a, w) => a + w.r, 0) / did.length * SC.cr) : null;
  o.labG = lab ? lab.g : null; if (lab && lab.n) o.labN = lab.n;
  o.midSt = exam.st; o.mid = exam.total == null ? null : exam.total; rtMid_(X, 'astro', sid, o);
  kpParts_(X, 'astro', sid, o); if (o.ed.ond) { delete o.up; if (o.ond >= SC_PASS.ond) delete o.need; } return scSum_(o);
}
function scSum_(o) {
  kpTotal_(o, SC, ['ond', 'cr', 'labG'], ['mid']);
  o.fix = []; if (o.ond < SC_PASS.ond) o.fix.push('ออนดีมานด์'); if (o.mid != null && o.mid < SC_PASS.mid) o.fix.push('กลางภาค');
  return o;
}
function scWorks_(C, me, bad, X) {   // one student's Classroom works: r = 0..1 when it counts, null while waiting · w.k names a problem the student can fix
  const row = C.by[me.sid] || [], room = scRoom_(me.cls)[0], K = {}; Object.keys(CG_W).forEach((k) => { K[CG_W[k]] = k; }); C.web = C.web || cgWeb_();
  const L = C.works.filter((w) => w.use && (!w.rooms.length || !room || w.rooms.indexOf(room) >= 0)).map((w) => {
    const raw = row[w.c], t = scTxt_(raw), n = Number(t), o = { name: w.name, full: w.full, due: w.due, use: w.use, count: w.count, r: null, t: 'รอครูตรวจ' }, b = C.web[me.sid + '|' + cgTitle_(w.name)];
    if (b && b.st === WEB_OK) o.web = b.n + ' ไฟล์ · ' + b.when; o.can = w.count && (t === '' || !!K[t]);   // can = show the upload button
    if (t === '') return o; if (t === '-' || t === 'ยกเว้น') { o.t = 'ยกเว้น'; o.count = false; return o; }
    if (K[t]) { const due = cgDueOf_(w.due); o.t = t; o.k = K[t]; if (o.k !== 'none' && (!due || new Date() > due)) o.r = 0; return o; }   // not a zero until the due date has passed
    if (t in CR_WORD) { o.t = t; if (w.badFull) return o; if (!w.full || CR_WORD[t] === 0) o.r = CR_WORD[t]; else o.t = t + ' รอครูตรวจ'; return o; }
    if (raw instanceof Date || !isFinite(n) || !w.full || n < 0 || n > w.full) { if (bad) bad.push(me.cls + ' เลขที่ ' + me.no + ' · งาน "' + w.name + '" ช่อง "' + t + '" อ่านไม่ได้'); return o; }
    o.r = n / w.full; o.t = n + '/' + w.full; return o;
  });
  return X ? L.map((o) => kpFix_(X, 'astro', me.sid, o)).concat(kpWorks_(X, 'astro', me)) : L;   // without X: only the Classroom works (used when a student sends pictures)
}
function homeInfo(sid, token) {   // the student home page of ม.4: everything in one call
  memOn_();
  const me = who_(sid, token); if (!me) throw new Error('SESSION');
  const prog = myProgress(sid, token), out = { prog: prog, exam: null, score: null, phys: null };
  out.ac = acMine_(me.sid); out.am = amMine_(me, out.ac); out.gd = { astro: gdFor_('astro', me), phys: pxRoom_(me) || me.cls === TEST_CLASS ? gdFor_('phys', me) : null };
  try { out.exam = examInfo(sid, token); } catch (e) {}
  try { out.phys = physInfo(sid, token); if (out.phys) out.phys.tried = !!tryRow_(me.sid); } catch (e) { out.physErr = 1; }
  const X = kpData_(); try { const rows = fxTidy_(fxRows_(), me.sid); X.fx = fxAll_(rows); out.fx = fxState_(me, prog, X, X.fx); } catch (e) {}
  try {
    if (!out.exam) return out;
    const show = scShow_(), x = out.exam, works = scWorks_(scClass_(), me, null, X), at = Number(PropertiesService.getScriptProperties().getProperty('CG_AT'));
    const s = scOne_(prog, { st: x.state, total: x.result ? x.result.total : null }, scLab_().by[me.sid], works, X, me.sid); s.show = show; s.works = works;
    if (!show) { const ed = s.ed; s.cr = s.labG = null; s.crDid = 0; kpHide_(s); ['ond', 'mid'].forEach((k) => { if (ed[k]) s.ed[k] = ed[k]; }); scSum_(s); }   // before the teacher announces: sent or not, but no score
    if (at) s.crAt = Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm');
    s.send = true; out.score = s; out.rt = rtInfo_('astro', me, s.ed.mid || s.mid0 == null ? s.mid : s.mid0, true);
  } catch (e) { out.scoreErr = 1; }
  return out;
}
function scoreAdmin(key) {
  exKey_(key); const lock = LockService.getScriptLock(); lock.waitLock(20000); try { scTabs_(); } finally { lock.releaseLock(); }
  const ss = SpreadsheetApp.getActiveSpreadsheet(), lab = scLab_(), C = scClass_(), X = Object.assign(kpData_(), { fx: fxAll_(fxTidy_(fxRows_())) }), bad = lab.bad.concat(C.bad), ex = {}, L = {}, E = examAdmin(key);   // also closes papers whose time has run out
  E.people.forEach((p) => { ex[p.sid] = p; }); collect_(ss).people.forEach((p) => { if (p.sid) L[p.sid] = p.L; });
  const roster = getRoster_(), people = roster.map((p) => { const e = ex[p.sid] || { st: 'none' }, w = scWorks_(C, p, bad, X), o = scOne_(L[p.sid] || {}, { st: e.st, total: e.total }, lab.by[p.sid], w, X, p.sid); delete o.max; delete o.bl; return Object.assign({ cls: p.cls, no: p.no, name: p.name, sid: p.sid, works: w.map(kpCell_) }, o); });
  const at = Number(PropertiesService.getScriptProperties().getProperty('CG_AT'));
  return { show: scShow_(), max: SC, classes: roster.map((p) => p.cls).filter((c, i, a) => a.indexOf(c) === i), people: people, bad: bad.slice(0, 30), badN: bad.length, url: ss.getUrl(), exam: E, kp: kpPack_(X, 'astro'), rt: rtPack_('astro', roster), fx: { open: fxOpen_(), by: X.fx }, at: at ? Utilities.formatDate(new Date(at), 'Asia/Bangkok', 'd/M HH:mm') : '',
    works: C.works.map((w) => ({ name: w.name, full: w.full, due: w.due, rooms: w.roomText, use: w.use })) };
}

/* ---------- ความเร็ว: หน้าแรกนักเรียนอ่านแต่ละแท็บครั้งเดียว แท็บที่ทุกคนใช้ร่วมกันจำไว้ 90 วินาที รายชื่อจำไว้ 5 นาที · ครูกดอะไรในหน้าครูแล้วล้างทันที ---------- */
let MEM_ = null; const shared_ = () => [GD_TAB, KP_W, KP_S, KP_E, KP_B, CR_TAB, SC_TAB, PX_SC, PX_Z.wk, PX_Z.sub, E5_Z.wk, E5_Z.sub, AM_TAB, AM_OK, RT_TAB], cache_ = () => CacheService.getScriptCache();
const fits_ = (j) => { let n = 0; for (let i = 0; i < j.length; i++) n += j.charCodeAt(i) > 127 ? 3 : 1; return n < 95000; };
function memOn_() { MEM_ = { v: {}, c: {}, pw: {} }; try { MEM_.c = cache_().getAll(shared_().map((n) => 't|' + n)) || {}; } catch (e) {} }
function memClear_() { try { cache_().removeAll(shared_().map((n) => 't|' + n)); } catch (e) {} }
function scVals_(name) {   // replaces the one in ClassroomScore; outside the student home page it always reads the sheet
  if (MEM_ && MEM_.v[name]) return MEM_.v[name]; if (MEM_ && MEM_.c['t|' + name]) return (MEM_.v[name] = JSON.parse(MEM_.c['t|' + name]));
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), v = sh && sh.getLastRow() ? sh.getDataRange().getValues() : []; if (!MEM_ || name === FX_TAB) return v;   // the remedial tab can change while the page loads
  MEM_.v[name] = v; if (shared_().indexOf(name) >= 0 && !v.some((r) => r.some((c) => c instanceof Date))) { try { const j = JSON.stringify(v); if (fits_(j)) cache_().put('t|' + name, j, 90); } catch (e) {} } return v;
}
function pwRow_(sid) { if (MEM_ && sid in MEM_.pw) return MEM_.pw[sid]; const v = pwSheet_().getDataRange().getValues(); let o = null; for (let i = 1; i < v.length && !o; i++) if (String(v[i][0]) === String(sid)) o = { i: i + 1, hash: v[i][1], salt: v[i][2], ver: String(v[i][3]) }; if (MEM_) MEM_.pw[sid] = o; return o; }
const LIST_ = {};
function list_(k, read, fresh) { if (!fresh && !LIST_[k]) { try { const j = cache_().get('l|' + k); if (j) LIST_[k] = JSON.parse(j); } catch (e) {} } if (fresh || !LIST_[k]) { LIST_[k] = read(); try { const j = JSON.stringify(LIST_[k]); if (LIST_[k].length && fits_(j)) cache_().put('l|' + k, j, 300); } catch (e) {} } return LIST_[k].map((p) => Object.assign({}, p)); }
function getRoster_(fresh) { return list_('m4', () => rosterSheet_(SpreadsheetApp.getActiveSpreadsheet()).getDataRange().getValues().slice(1).filter((r) => r[0] && r[2]).map((r) => ({ cls: String(r[0]), no: Number(r[1]), name: String(r[2]), sid: String(r[3] || '').trim() })), fresh === true); }
function e5List_(fresh) { return list_('m5', e5Read_, fresh === true); }
function student_(sid) { sid = String(sid || '').trim(); const f = (L) => L.filter((p) => p.sid === sid)[0] || null; return sid ? f(getRoster_()) || (e5List_().some((p) => p.sid === sid) ? null : f(getRoster_(true))) : null; }   // someone just added to the sheet is found at once

/* ประตูรับคำสั่งจากหน้าเว็บ ชุดล่าสุด (ต้องอยู่ล่างสุดของทั้งโปรเจกต์) */
function doPost(e) {
  const F = { checkId, setPassword, login, myProgress, saveResult, lessonCtx, getDashboard, resetPassword, resetTestUsers,
    examInfo, examStart, examSave, examSubmit, examAdmin, examSet, examReset, examDemo, homeInfo, scoreAdmin, scoreSet, scorePull, workSend, scoreWeb, scoreView, scoreRedo,
    physInfo, physStart, physSave, physInk, physSubmit, physAdmin, physSet, physPull, physView, physMark, physReset,
    e5Info, e5Start, e5Save, e5Submit, e5Admin, e5Set, e5Mark, e5Reset, e5Pull, kpEdit, kpWork, kpFill, kpBonus, kpBonusDel, kpUse, acAsk, acDo, gdSet, physTry, physTryList, physTryView, fxInfo, fxStart, fxSave, fxSubmit, fxSet, fxReset, amSay, rtSet, rtWork, rtReset };
  let out;
  try { const q = JSON.parse(e.postData.contents); if (!F[q.fn]) throw new Error('unknown'); out = { ok: true, data: F[q.fn].apply(null, q.args || []) }; if (/^(kp|acDo|gdSet|score(Set|Pull|Redo)|(phys|e5)(Set|Pull|Mark)|fxSet|rt(Set|Work|Reset)|resetPassword)/.test(q.fn)) memClear_(); }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
