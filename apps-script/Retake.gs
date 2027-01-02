/* ===== สอบแก้กลางภาค ทั้ง 3 วิชา (ครูสั่ง 2 ม.ค. 2570) =====
   คนที่กลางภาคจริงต่ำกว่า 10/20: รอบ 1 สอบชุดเดิม · ยังไม่ถึง 10 จึงสอบรอบ 2 ชุดใหม่ · ยังไม่ถึงอีกทำงานซ่อมเสริม ครูกดผ่านให้ · ผ่านได้ 10 ไม่เกินนี้ ไม่ผ่านใช้คะแนนที่ดีที่สุด
   ใช้ห้องสอบและแท็บเดิมทั้งหมด แถวของสอบแก้ใช้รหัส "รหัสนักเรียน#1" และ "#2" จึงไม่ปนกับผลสอบจริง · แท็บ "สอบแก้กลางภาค" = ผลรวมที่เอาไปคิดคะแนน
   ข้อสอบรอบ 2 อยู่ใน RetakeBank.gs ห้ามขึ้น GitHub */
const RT_TAB = 'สอบแก้กลางภาค', RT_N = { astro: 'ดาราศาสตร์ ม.4', phys: 'ฟิสิกส์ ม.4', m5: 'ดาราศาสตร์ ม.5' }, RT_PASS = 10; KP_HEAD[RT_TAB] = ['เวลา', 'วิชา', 'ห้อง', 'เลขที่', 'ชื่อ', 'รหัสนักเรียน', 'รอบ 1 ชุดเดิม (20)', 'รอบ 2 ชุดใหม่ (20)', 'งานซ่อมเสริม', 'ผล'];
PX_BANK['4/0'] = RT_PX; PX_WRITTEN['4/0'] = RT_PW; PX_FIG.rtFS = RT_PNG.rtFS; PX_FIG.rtFX = RT_PNG.rtFX;
const rtCut_ = (sid) => { const m = String(sid || '').match(/^(.+)#([12])$/); return m ? [m[1], Number(m[2])] : null; };
const rtP_ = (p, k) => Object.assign({}, p, { sid: p.sid + '#' + k, name: p.name + ' (สอบแก้ ' + k + ')', rt: k, sid0: p.sid });
function exMe_(sid, token) { const c = rtCut_(sid), me = who_(c ? c[0] : sid, token); if (!me) throw new Error('SESSION'); return c ? rtP_(me, c[1]) : me; }   // replaces the one in Exam

function rtAll_() { const o = {}, back = {}; Object.keys(RT_N).forEach((k) => { back[RT_N[k]] = k; }); scVals_(RT_TAB).slice(1).forEach((r) => { const s = back[scTxt_(r[1])]; if (s) o[s + '|' + scTxt_(r[5])] = { r: [kpNum_(r[6]), kpNum_(r[7])], work: scTxt_(r[8]) === 'ผ่าน' }; }); return o; }
const rtOk_ = (x) => !!x && (x.work || x.r.some((v) => v != null && v >= RT_PASS));
function rtPut_(s, me, f) {   // f = { k: 1 | 2, v: score | null } or { work: true | false } · the caller holds the lock
  const sid = me.sid0 || me.sid, sh = kpTab_(RT_TAB), v = sh.getDataRange().getValues(); let at = 0; for (let i = 1; i < v.length; i++) if (scTxt_(v[i][1]) === RT_N[s] && scTxt_(v[i][5]) === String(sid)) at = i + 1;
  const old = at ? v[at - 1] : [], x = { r: [kpNum_(old[6]), kpNum_(old[7])], work: scTxt_(old[8]) === 'ผ่าน' }; if (f.k) x.r[f.k - 1] = f.v; else x.work = !!f.work;
  const t = (n) => n == null ? '' : String(n), line = [kpNow_(), RT_N[s], me.cls, me.no, String(me.name).replace(/ \(สอบแก้ \d\)$/, ''), sid, t(x.r[0]), t(x.r[1]), x.work ? 'ผ่าน' : '', rtOk_(x) ? 'ผ่าน ได้ 10' : x.r[0] == null && x.r[1] == null ? '' : 'ยังไม่ผ่าน'].map(String);
  if (at) sh.getRange(at, 1, 1, line.length).setValues([line]); else kpAdd_(RT_TAB, [line]); try { cache_().remove('t|' + RT_TAB); } catch (e) {} return x;
}
function rtMid_(X, s, sid, o) {   // the midterm score that counts; the real one is kept as mid0
  const x = X.rt && X.rt[s + '|' + sid]; if (!x || o.mid == null) return; o.rt = x; if (o.mid >= RT_PASS) return;
  const v = rtOk_(x) ? RT_PASS : Math.max(o.mid, x.r[0] || 0, x.r[1] || 0); if (v !== o.mid) { o.mid0 = o.mid; o.mid = v; }
}
function rtOpen_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('RT_OPEN') || '{}'); } catch (e) { return {}; } }   // { astro: { 'ม.4/1': 1 | 2 }, ... } 1 = the same paper only, 2 = also the new one
const rtRoom_ = (s, me) => s === 'astro' ? me.cls : s === 'phys' ? pxRoom_(me) : e5Room_(me), rtTest_ = (me) => me.cls === TEST_CLASS || me.cls === E5_TEST, rtLvl_ = (s, me) => rtTest_(me) ? 2 : Number((rtOpen_()[s] || {})[rtRoom_(s, me)]) || 0;
const rtFind_ = (s, sid) => ({ astro: exFind_, phys: pxFind_, m5: e5Row_ })[s](sid), rtGo_ = (s, r) => r.st === { astro: 'doing', phys: 'mc', m5: 'do' }[s], rtDue_ = (s, r) => rtGo_(s, r) && ({ astro: exOver_, phys: pxDue_, m5: e5Due_ })[s](r);
function rtTot_(s, r, me) { return !r || rtGo_(s, r) ? null : s === 'astro' ? (r.res ? r.res.total : null) : s === 'phys' ? pxScore_(r, me).total : e5Score_(r).total; }
function rtTick_(s, sid, me) {   // closes a paper whose time has run out
  let r = rtFind_(s, sid); if (!r || !rtDue_(s, r)) return r;
  return exLocked_(() => { r = rtFind_(s, sid); if (rtDue_(s, r)) { if (s === 'astro') { const res = exFinish_(r, me, r.save, 'auto'); if (me.rt) rtPut_(s, me, { k: me.rt, v: res.total }); } else if (s === 'phys') pxTick_(r, me); else e5Tick_(r, me); } return rtFind_(s, sid); });
}
function rtReal_(s, me, X) { const e = (X || kpData_()).ed[s + '|' + me.sid + '|mid']; return e ? e.v : rtTot_(s, rtFind_(s, me.sid), me); }   // me = the student without #
function rtCan_(s, me, X) {   // may this student start round me.rt now?
  const p = Object.assign({}, me, { sid: me.sid0 }), x = rtAll_()[s + '|' + p.sid] || { r: [null, null] }; if (rtLvl_(s, p) < me.rt || (rtOk_(x) && !rtTest_(p))) return false; if (rtTest_(p)) return true;
  const real = rtReal_(s, p, X); return real != null && real < RT_PASS && (me.rt === 1 || x.r[0] != null);
}
function rtInfo_(s, me, real, shown) {   // for the student's home page; null = nothing to show · shown = the midterm scores are announced
  const test = rtTest_(me); if (!test && !(real != null && real < RT_PASS)) return null;
  const x = rtAll_()[s + '|' + me.sid] || { r: [null, null], work: false }, lvl = rtLvl_(s, me), o = { k: 1, st: 'none', lvl: lvl, real: shown ? real : null, r: shown ? x.r : [null, null] };
  if (rtOk_(x) && !test) { o.st = 'pass'; return shown ? o : null; }
  for (let k = 1; k <= 2; k++) { const r = rtTick_(s, me.sid + '#' + k, rtP_(me, k)); o.k = k; if (!r) { o.st = 'none'; break; } if (rtGo_(s, r)) { o.st = 'doing'; break; } const t = rtTot_(s, r, me); if (t == null) { o.st = 'wait'; break; } o.st = k === 2 ? 'work' : 'none'; if (shown) o.r = o.r.map((v, i) => i === k - 1 ? t : v); }
  o.open = o.st === 'none' && lvl >= o.k; return shown || o.open || o.st === 'doing' ? o : null;
}

/* ---------- แล็บกริ๊ง: ชุดนี้แทนของเดิมในไฟล์ Exam ให้สอบแก้ได้ด้วย ---------- */
function rtPaper_(start) { const desks = {}; for (let n = 1; n <= EX_DESKS; n++) desks[n] = RT_GEN[n](desks); const order = []; for (let i = 0; i < EX_DESKS; i++) order.push((start - 1 + i) % EX_DESKS + 1); return { order: order, desks: desks }; }
function examInfo(sid, token) {
  const me = exMe_(sid, token), S = exSet_(), row = rtTick_('astro', me.sid, me), rev = S.reveal && !me.rt;
  const out = { me: { name: me.name, cls: me.cls, no: me.no }, open: me.rt ? rtCan_('astro', me) : S.open.indexOf(me.cls) >= 0, reveal: rev, state: !row ? 'none' : row.st === 'doing' ? 'doing' : 'done' };
  if (out.state === 'done') out.result = exView_(row, rev); return out;
}
function examStart(sid, token) {
  const me = exMe_(sid, token), give = (r) => { if (r.st !== 'doing') throw new Error('DONE'); return { paper: exStrip_(r.paper), elapsed: Date.now() - r.t0, save: r.save }; };
  let row = exFind_(me.sid); if (row) return give(row); if (me.rt ? !rtCan_('astro', me) : exSet_().open.indexOf(me.cls) < 0) throw new Error('CLOSED');
  return exLocked_(() => { row = exFind_(me.sid); if (row) return give(row); const start = (Number(me.no) * 7) % EX_DESKS + 1, paper = me.rt === 2 ? rtPaper_(start) : exPaper_(start); exSheet_().appendRow([me.sid, Date.now(), JSON.stringify(paper), '', 'doing', '', '']); return { paper: exStrip_(paper), elapsed: 0, save: { ans: {} } }; });
}
function examSubmit(d) {
  const me = exMe_(d && d.sid, d && d.token);
  return exLocked_(() => { const row = exFind_(me.sid); if (!row) throw new Error('ยังไม่ได้เริ่มสอบ'); if (row.st !== 'done') { const res = exFinish_(row, me, exMerge_(row.save, exClean_(d)), 'done'); if (me.rt) rtPut_('astro', me, { k: me.rt, v: res.total }); } return exView_(exFind_(me.sid), exSet_().reveal && !me.rt); });
}

/* ---------- ครู ---------- */
function rtPack_(s, list) {   // what the teacher page needs besides the normal list
  const who = {}; list.forEach((p) => { who[p.sid] = p; }); const sh = { astro: exSheet_, phys: pxSheet_, m5: e5Sheet_ }[s](), obj = { astro: exObj_, phys: pxObj_, m5: e5Obj_ }[s], rows = {}, todo = [];
  sh.getDataRange().getValues().forEach((v, i) => {
    const c = i && rtCut_(v[0]); if (!c || !who[c[0]]) return; const me = rtP_(who[c[0]], c[1]); let r = obj(v, i + 1); if (rtDue_(s, r)) r = rtTick_(s, me.sid, me);
    const t = rtTot_(s, r, me), o = { st: rtGo_(s, r) ? 'go' : t == null ? 'wait' : 'done', t: t, leaves: r.save.leaves || 0, auto: r.save.auto || 0 }; (rows[c[0]] = rows[c[0]] || {})[c[1]] = o;
    if (s === 'm5' && !rtGo_(s, r)) e5B_(me.sid).X.filter((x) => x.y === 'text' && r.res[x.id] === null).forEach((x) => todo.push({ sid: me.sid, cls: me.cls, no: me.no, id: x.id, l: x.l, key: x.key, p: x.p, t: r.save.w[x.id], v: r.mark[x.id] == null ? null : r.mark[x.id] }));
  });
  const all = rtAll_(), R = {}; Object.keys(all).forEach((k) => { const p = k.split('|'); if (p[0] === s) R[p[1]] = all[k]; }); return { open: rtOpen_()[s] || {}, rows: rows, R: R, todo: todo };
}
function rtSet(key, d) { exKey_(key); if (!RT_N[d.s]) throw new Error('ไม่รู้จักวิชานี้'); return exLocked_(() => { const o = rtOpen_(), m = o[d.s] = o[d.s] || {}, n = Number(d.lvl); if (n === 1 || n === 2) m[String(d.room)] = n; else delete m[String(d.room)]; PropertiesService.getScriptProperties().setProperty('RT_OPEN', JSON.stringify(o)); return m; }); }
function rtOne_(s, sid) { const p = s === 'm5' ? e5Find_(sid) : webMe_(sid); if (!p || !RT_N[s]) throw new Error('ไม่พบนักเรียน'); return p; }
function rtWork(key, d) { exKey_(key); const p = rtOne_(d.s, d.sid); return exLocked_(() => rtPut_(d.s, p, { work: !!d.on })); }
function rtReset(key, d) { exKey_(key); const p = rtOne_(d.s, d.sid), k = Number(d.k) === 2 ? 2 : 1; ({ astro: examReset, phys: physReset, m5: e5Reset })[d.s](key, p.sid + '#' + k); return exLocked_(() => rtPut_(d.s, p, { k: k, v: null })); }
function examDemo(key, k) { exKey_(key); return Number(k) === 2 ? rtPaper_(1) : exPaper_(1); }   // replaces the one in Exam
