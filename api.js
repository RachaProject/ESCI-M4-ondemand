/* Lets the pages talk to the teacher's Apps Script (address in config.js) the same way they do inside Apps Script:
   google.script.run.withSuccessHandler(ok).withFailureHandler(err).fn(args...) -> POST {fn, args} to the web app. */
(function () {
  if (window.google && window.google.script) return;   // inside Apps Script already
  const FNS = ['checkId', 'setPassword', 'login', 'myProgress', 'saveResult', 'lessonCtx', 'getDashboard', 'resetPassword', 'resetTestUsers',
    'examInfo', 'examStart', 'examSave', 'examSubmit', 'examAdmin', 'examSet', 'examReset', 'examDemo', 'homeInfo', 'scoreAdmin', 'scoreSet', 'scorePull', 'workSend', 'scoreWeb', 'scoreView', 'scoreRedo',
    'physInfo', 'physStart', 'physSave', 'physInk', 'physSubmit', 'physAdmin', 'physSet', 'physPull', 'physView', 'physMark', 'physReset',
    'e5Info', 'e5Start', 'e5Save', 'e5Submit', 'e5Admin', 'e5Set', 'e5Mark', 'e5Reset', 'kpEdit', 'kpWork', 'kpFill', 'kpBonus', 'kpBonusDel', 'kpUse', 'e5Pull', 'acAsk', 'acDo', 'gdSet', 'physTry', 'physTryList', 'physTryView', 'fxInfo', 'fxStart', 'fxSave', 'fxSubmit', 'fxSet', 'fxReset', 'amSay', 'rtSet', 'rtWork', 'rtReset'];
  function runner(ok, err) {
    const r = { withSuccessHandler: (h) => runner(h, err), withFailureHandler: (h) => runner(ok, h) };
    FNS.forEach((fn) => { r[fn] = (...args) => {
      fetch(window.SITE.api, { method: 'POST', body: JSON.stringify({ fn, args }) })   // text/plain: no CORS preflight
        .then((x) => x.json())
        .then((j) => { if (j.ok) { if (ok) ok(j.data); } else if (err) err(new Error(j.error)); })
        .catch(() => { if (err) err(new Error('เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ ลองใหม่อีกครั้ง')); });
    }; });
    return r;
  }
  window.google = { script: { run: runner(null, null) } };
})();
