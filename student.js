/* Cổng thí sinh: vào phòng, làm bài, giám sát chống gian lận, xem kết quả */
(function () {
  'use strict';
  var boot = JSON.parse(document.getElementById('boot').textContent);
  var ROOM = boot.room;
  var TOKEN_KEY = 'pyproctor:token:' + ROOM;
  var PROFILE_KEY = 'pyproctor:profile';
  var DEBOUNCE_MS = 1500;                 // gom các tín hiệu rời trang liền kề thành một lần vi phạm
  var PRIO = { window_blur: 1, fullscreen_exit: 2, tab_switch: 3 };
  var VLABEL = {
    tab_switch: 'Chuyển tab / thu nhỏ trình duyệt / khóa màn hình',
    window_blur: 'Rời cửa sổ bài thi (mở ứng dụng hoặc cửa sổ khác)',
    fullscreen_exit: 'Thoát chế độ toàn màn hình',
    screenshot: 'Chụp màn hình / in trang',
    devtools: 'Mở công cụ nhà phát triển (F12 / Inspect)',
    copy_attempt: 'Cố sao chép, cắt hoặc dán nội dung bài thi'
  };
  var INSTANT_GAP = { screenshot: 3000, devtools: 60000, copy_attempt: 5000 };   // khoảng cách tối thiểu giữa 2 lần ghi cùng loại
  var QUEUE_KEY = 'pyproctor:queue:' + ROOM;

  /* ---------- lưu trữ cục bộ (có dự phòng khi trình duyệt chặn localStorage) ---------- */
  var mem = {};
  function lsGet(k) { try { return window.localStorage.getItem(k); } catch (e) { return mem[k] || null; } }
  function lsSet(k, v) { try { window.localStorage.setItem(k, v); } catch (e) { mem[k] = v; } }
  function lsDel(k) { try { window.localStorage.removeItem(k); } catch (e) { delete mem[k]; } }

  /* ---------- trạng thái ---------- */
  var S = {
    token: null, student: null, exam: null, questions: [], answers: {}, deadline: 0,
    maxViol: 3, enforce: 'flag', violations: 0, cur: 0, submitting: false, finished: false,
    info: null, lastType: null
  };
  var socket = null, timerId = null, syncId = null, retryId = null, pollId = null, scheduledId = null;
  var monitoring = false, lockdown = false, guardsInstalled = false;
  var episode = null, lastEnd = 0, wantFs = false;
  var queue = [];
  var devtoolsId = null, wmId = null, screenId = null, keysTimer = null;
  var lastInstant = {}, curtainOn = {}, screenNoted = false, lastTabNote = 0;
  var tabId = null, bc = null;

  /* đồng hồ: dựa trên giờ máy chủ + bộ đếm đơn điệu (không bị ảnh hưởng khi đổi giờ máy) */
  var clk = { server: 0, perf: 0 };
  function setClock(sn) { if (typeof sn === 'number') { clk.server = sn; clk.perf = performance.now(); } }
  function serverNow() { return clk.server + (performance.now() - clk.perf) / 1000; }

  /* ---------- tiện ích giao diện ---------- */
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) { e.className = cls; }
    if (text !== undefined && text !== null) { e.textContent = text; }
    return e;
  }
  function show(name) {
    ['loading', 'error', 'welcome', 'exam', 'result'].forEach(function (n) {
      document.getElementById('screen-' + n).classList.toggle('hidden', n !== name);
    });
    window.scrollTo(0, 0);
  }
  function netText(ok) { document.getElementById('netbar').classList.toggle('hidden', ok || S.finished); }
  function showInfo(title, text) {
    document.getElementById('info-title').textContent = title;
    document.getElementById('info-body').textContent = text;
    openModal('modal-info');
  }
  function showError(title, text, retry) {
    document.getElementById('err-title').textContent = title;
    document.getElementById('err-text').textContent = text;
    document.getElementById('err-retry').style.display = retry ? '' : 'none';
    show('error');
  }
  function errMsg(e) {
    if (e && e.status) { return e.message; }
    return 'Không kết nối được máy chủ. Hãy kiểm tra Wi-Fi rồi thử lại.';
  }
  function fmtScore(n) { return String(Math.round(n * 100) / 100); }

  /* ---------- toàn màn hình ---------- */
  function fsSupported() { var d = document.documentElement; return !!(d.requestFullscreen || d.webkitRequestFullscreen); }
  function isFs() { return !!(document.fullscreenElement || document.webkitFullscreenElement); }
  function reqFs() {
    try {
      var d = document.documentElement;
      var p = d.requestFullscreen ? d.requestFullscreen() : (d.webkitRequestFullscreen ? d.webkitRequestFullscreen() : null);
      if (p && p.catch) { p.catch(function () { }); }
    } catch (e) { /* bỏ qua */ }
  }
  function exitFs() {
    try {
      if (isFs()) {
        var p = (document.exitFullscreen || document.webkitExitFullscreen).call(document);
        if (p && p.catch) { p.catch(function () { }); }
      }
    } catch (e) { /* bỏ qua */ }
  }

  /* =====================================================================
   *  1. MÀN HÌNH CHÀO + VÀO PHÒNG
   * ===================================================================== */
  function init() {
    show('loading');
    api('/api/room/' + encodeURIComponent(ROOM), { method: 'GET' }).then(function (info) {
      S.info = info; setClock(info.server_now);
      var tok = lsGet(TOKEN_KEY);
      if (!tok) { renderWelcome(); return; }
      return api('/api/resume', { body: { room: ROOM, token: tok } }).then(handlePayload).catch(function (e) {
        if (e.status === 401 || e.status === 404) { lsDel(TOKEN_KEY); renderWelcome(); }
        else { showError('Không thể tải bài làm', errMsg(e), true); }
      });
    }).catch(function (e) {
      showError('Không thể vào phòng thi', errMsg(e), e.status !== 404);
    });
  }

  function renderWelcome() {
    var info = S.info, ex = info.exam;
    clearTimeout(scheduledId);
    document.getElementById('w-room').textContent = ROOM;
    document.getElementById('w-title').textContent = ex.title;
    document.getElementById('w-subject').textContent = [ex.subject, ex.grade_class].filter(Boolean).join(' · ');
    var chips = document.getElementById('w-chips'); chips.innerHTML = '';
    [ex.question_count + ' câu hỏi', ex.duration_mins + ' phút', 'Tối đa ' + ex.max_violations + ' lần cảnh báo']
      .forEach(function (t) { chips.appendChild(el('span', 'chip', t)); });
    document.getElementById('w-desc').textContent = ex.description || '';
    document.getElementById('w-desc').classList.toggle('hidden', !ex.description);

    var rules = document.getElementById('w-rules'); rules.innerHTML = '';
    rules.appendChild(el('b', '', 'Quy định giám sát'));
    var ul = el('ul');
    [
      'Bài thi được giám sát tự động: chuyển tab, thu nhỏ trình duyệt, mở ứng dụng khác hoặc thoát toàn màn hình sẽ được ghi nhận ngay và báo cho giám thị.',
      'Được cảnh báo tối đa ' + ex.max_violations + ' lần; vi phạm quá ngưỡng thì ' +
      (ex.enforce_mode === 'force' ? 'bài làm bị thu ngay lập tức.' : 'bài làm bị đánh dấu vi phạm nghiêm trọng.'),
      'Sao chép, dán, chuột phải và các phím tắt liên quan bị vô hiệu hóa trong lúc thi.',
      'Thời gian làm bài là ' + ex.duration_mins + ' phút kể từ khi bấm «Bắt đầu». Hết giờ hệ thống tự thu bài.',
      'Nếu mất kết nối, hãy mở lại đường link bằng đúng thiết bị này: bài làm được lưu tự động và có thể làm tiếp.'
    ].forEach(function (t) { ul.appendChild(el('li', '', t)); });
    rules.appendChild(ul);

    var st = document.getElementById('w-status'); st.innerHTML = '';
    var form = document.getElementById('w-formcard');
    form.classList.add('hidden');
    function note(cls, text) { var d = el('div', 'alert ' + cls, text); st.appendChild(d); }
    if (info.state === 'open') {
      form.classList.remove('hidden');
    } else if (info.state === 'scheduled') {
      note('info', 'Phòng thi chưa mở. Dự kiến mở lúc ' + new Date(info.starts_at * 1000).toLocaleString('vi-VN') + '. Trang sẽ tự động cập nhật.');
      scheduledId = setTimeout(pollRoom, 5000);
    } else if (info.state === 'entry_closed') {
      note('warn', 'Đã hết thời gian cho phép vào phòng thi. Nếu bạn đang làm dở bài, hãy mở lại đường link trên đúng thiết bị đã dùng.');
    } else {
      note('warn', 'Phòng thi đã đóng.');
    }

    document.getElementById('btn-start').disabled = !document.getElementById('f-agree').checked;
    var prof = null;
    try { prof = JSON.parse(lsGet(PROFILE_KEY) || 'null'); } catch (e) { prof = null; }
    if (prof) {
      if (!document.getElementById('f-code').value) { document.getElementById('f-code').value = prof.code || ''; }
      if (!document.getElementById('f-name').value) { document.getElementById('f-name').value = prof.name || ''; }
      if (!document.getElementById('f-class').value) { document.getElementById('f-class').value = prof.klass || ''; }
    }
    show('welcome');
  }

  function pollRoom() {
    api('/api/room/' + encodeURIComponent(ROOM), { method: 'GET' }).then(function (info) {
      S.info = info; setClock(info.server_now); renderWelcome();
    }).catch(function () { scheduledId = setTimeout(pollRoom, 5000); });
  }

  document.getElementById('f-agree').addEventListener('change', function () {
    document.getElementById('btn-start').disabled = !this.checked;
  });
  document.getElementById('err-retry').addEventListener('click', function () { location.reload(); });

  document.getElementById('btn-start').addEventListener('click', function () {
    var btn = this, errBox = document.getElementById('w-error');
    errBox.classList.add('hidden');
    var code = document.getElementById('f-code').value.trim();
    var name = document.getElementById('f-name').value.trim();
    var klass = document.getElementById('f-class').value.trim();
    if (!code || name.length < 2) {
      errBox.textContent = 'Vui lòng nhập Mã số và Họ tên (ít nhất 2 ký tự).'; errBox.classList.remove('hidden'); return;
    }
    if (fsSupported()) { reqFs(); }       // phải gọi ngay trong sự kiện bấm nút để được trình duyệt chấp nhận
    btn.disabled = true; btn.textContent = 'Đang vào phòng thi...';
    api('/api/join', { body: { room: ROOM, student_code: code, student_name: name, student_class: klass, token: lsGet(TOKEN_KEY) || '' } })
      .then(function (p) {
        lsSet(PROFILE_KEY, JSON.stringify({ code: code, name: name, klass: klass }));
        handlePayload(p);
      }).catch(function (e) {
        exitFs();
        btn.disabled = false; btn.textContent = 'Bắt đầu làm bài';
        errBox.textContent = errMsg(e); errBox.classList.remove('hidden');
        if (e.data && (e.data.code === 'closed' || e.data.code === 'entry_closed' || e.data.code === 'scheduled')) { pollRoom(); }
      });
  });

  function handlePayload(p) {
    setClock(p.server_now);
    S.token = p.token; lsSet(TOKEN_KEY, p.token);
    S.student = p.student; S.exam = p.exam;
    S.maxViol = p.max_violations; S.enforce = p.enforce_mode; S.violations = p.violations;
    if (p.state === 'in_progress') {
      S.questions = p.questions; S.answers = p.answers || {}; S.deadline = p.deadline;
      startExam();
    } else {
      showResult(p);
    }
  }

  /* =====================================================================
   *  2. LÀM BÀI
   * ===================================================================== */
  function isAnswered(q) {
    var v = S.answers[q.id];
    if (q.type === 'tfgroup') { return !!v && typeof v === 'object' && Object.keys(v).length === q.options.length; }
    if (q.type === 'multiple') { return Array.isArray(v) && v.length > 0; }
    if (q.type === 'short') { return typeof v === 'string' && v.trim() !== ''; }
    return typeof v === 'number';
  }
  function answeredCount() { return S.questions.filter(isAnswered).length; }

  /* chặn mở cùng một bài thi ở nhiều tab/cửa sổ của cùng trình duyệt */
  function claimTab(cb) {
    tabId = newId();
    if (!('BroadcastChannel' in window)) { cb(false); return; }
    var done = false;
    try { bc = new window.BroadcastChannel('pyproctor-' + ROOM); } catch (e) { cb(false); return; }
    bc.onmessage = function (ev) {
      var m = ev.data || {};
      if (m.t === 'hello' && m.id !== tabId && S.started && !S.finished && m.k === String(S.token).slice(0, 12)) {   // chỉ tab của CÙNG thí sinh
        bc.postMessage({ t: 'taken', to: m.id });
        if (Date.now() - lastTabNote > 10000) { lastTabNote = Date.now(); enqueue('add', newId(), { type: 'multi_tab' }); }
      } else if (m.t === 'taken' && m.to === tabId && !done) { done = true; cb(true); }
    };
    bc.postMessage({ t: 'hello', id: tabId, k: String(S.token).slice(0, 12) });
    setTimeout(function () { if (!done) { done = true; cb(false); } }, 400);
  }

  function startExam() {
    claimTab(function (blocked) {
      if (blocked) {
        S.blocked = true;
        try { bc.close(); } catch (e) { /* bỏ qua */ }
        showError('Bài thi đang mở ở tab khác',
          'Bài thi này đang được làm ở một tab hoặc cửa sổ khác của trình duyệt. Hãy đóng tab này và tiếp tục ở tab đó. ' +
          'Nếu đã đóng tab kia, hãy tải lại trang.', true);
        return;
      }
      beginExam();
    });
  }

  /* ---------- màn che nội dung (khi rời trang, bấm tổ hợp phím chụp màn hình, mở DevTools...) ---------- */
  function curtain(name, on) {
    if (on) { curtainOn[name] = true; } else { delete curtainOn[name]; }
    var c = document.getElementById('curtain');
    if (c) { c.classList.toggle('hidden', !(lockdown && Object.keys(curtainOn).length)); }
  }
  function curtainClear() { curtainOn = {}; var c = document.getElementById('curtain'); if (c) { c.classList.add('hidden'); } }
  function curtainBriefly(name, ms) {
    curtain(name, true);
    clearTimeout(keysTimer);
    keysTimer = setTimeout(function () { curtain(name, false); }, ms);
  }

  /* ---------- hình mờ định danh: ảnh chụp / ảnh chụp bằng điện thoại đều truy ra được thí sinh ---------- */
  function buildWatermark() {
    var NS = 'http://www.w3.org/2000/svg';
    var text = S.student.code + ' · ' + S.student.name + ' · ' + ROOM;
    function svgEl(tag, attrs) {
      var e = document.createElementNS(NS, tag);
      Object.keys(attrs || {}).forEach(function (k) { e.setAttribute(k, attrs[k]); });
      return e;
    }
    var d = document.createElement('div');
    d.id = 'wm';
    d.setAttribute('aria-hidden', 'true');
    d.style.cssText = 'position:fixed;left:0;top:0;right:0;bottom:0;z-index:150;pointer-events:none;';
    var svg = svgEl('svg', { width: '100%', height: '100%' });
    var defs = svgEl('defs');
    var pat = svgEl('pattern', { id: 'wmp', width: '340', height: '210', patternUnits: 'userSpaceOnUse' });
    var g = svgEl('g', { transform: 'rotate(-28 170 105)', 'font-family': 'Arial, sans-serif', 'font-size': '15',
      'font-weight': '700', fill: '#0f172a', 'fill-opacity': '0.14', 'text-anchor': 'middle' });
    [90, 150].forEach(function (y) {
      var t = svgEl('text', { x: '170', y: String(y) });
      t.textContent = text;            // textContent: không cần escape, không chạy được HTML
      g.appendChild(t);
    });
    pat.appendChild(g); defs.appendChild(pat); svg.appendChild(defs);
    svg.appendChild(svgEl('rect', { width: '100%', height: '100%', fill: 'url(#wmp)' }));
    d.appendChild(svg);
    return d;
  }
  function installWatermark() {
    var old = document.getElementById('wm');
    if (old && old.parentNode) { old.parentNode.removeChild(old); }
    document.body.appendChild(buildWatermark());
  }
  function checkWatermark() {
    if (!lockdown) { return; }
    var d = document.getElementById('wm');
    var bad = !d || !d.parentNode;
    if (!bad) {
      var cs = window.getComputedStyle(d);
      bad = cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) < 0.5;
    }
    if (bad) { installWatermark(); }
  }
  function removeWatermark() {
    var d = document.getElementById('wm');
    if (d && d.parentNode) { d.parentNode.removeChild(d); }
  }

  /* ---------- hàng đợi sự kiện giám sát được lưu bền: không mất khi tải lại trang / mất mạng ---------- */
  function persistQueue() {
    try {
      lsSet(QUEUE_KEY, JSON.stringify(queue.map(function (it) { return { op: it.op, eid: it.eid, extra: it.extra, t: it.t }; })));
    } catch (e) { /* bỏ qua */ }
  }
  function loadQueue() {
    var saved = [];
    try { saved = JSON.parse(lsGet(QUEUE_KEY) || '[]'); } catch (e) { saved = []; }
    saved.forEach(function (it) {
      if (!it || !it.op || !it.eid || Date.now() - it.t > 86400000) { return; }
      var dup = queue.some(function (x) { return x.op === it.op && x.eid === it.eid; });
      if (!dup) { queue.push({ op: it.op, eid: it.eid, extra: it.extra || {}, t: it.t, inflight: 0 }); }
    });
  }

  /* ---------- phát hiện DevTools và nhiều màn hình ---------- */
  function checkDevtools() {
    if (!monitoring || S.finished) { return; }
    var t0 = performance.now();
    debugger;                       // chỉ dừng khi DevTools đang mở -> thời gian trôi qua tăng vọt
    if (performance.now() - t0 > 160) { curtain('devtools', true); instant('devtools'); }
    else { curtain('devtools', false); }
  }
  function checkScreens() {
    if (screenNoted || !monitoring || S.finished) { return; }
    try {
      if (window.screen && window.screen.isExtended === true) {
        screenNoted = true; enqueue('add', newId(), { type: 'multi_screen' });
      }
    } catch (e) { /* bỏ qua */ }
  }

  function beginExam() {
    S.finished = false; S.submitting = false; S.started = true;
    document.getElementById('who').textContent = S.student.name + ' · ' + S.student.code;
    buildNav();
    renderQ(0);
    updateProgress();
    show('exam');
    lockdown = true;
    document.getElementById('btn-submit').disabled = false;
    installGuards();
    monitoring = true;
    installWatermark();
    clearInterval(wmId); wmId = setInterval(checkWatermark, 2000);
    clearInterval(devtoolsId); devtoolsId = setInterval(checkDevtools, 2500);
    clearInterval(screenId); screenId = setInterval(checkScreens, 5000); checkScreens();
    loadQueue();
    window.onbeforeunload = function (e) { e.preventDefault(); e.returnValue = ''; return ''; };
    clearInterval(timerId); timerId = setInterval(tickTimer, 250); tickTimer();
    clearInterval(syncId); syncId = setInterval(syncNow, 15000);
    clearInterval(retryId); retryId = setInterval(function () { queue.slice().forEach(sendItem); }, 4000);
    connectSocket();
    updateGuard();
    queue.slice().forEach(sendItem);
  }

  function tickTimer() {
    var rem = S.deadline - serverNow();
    var t = document.getElementById('timer');
    t.textContent = fmtSecs(rem);
    t.classList.toggle('low', rem < 60);
    if (rem <= 0 && !S.submitting && !S.finished) { submitExam(true); }
  }

  function buildNav() {
    var nav = document.getElementById('qnav'); nav.innerHTML = '';
    var curSec = 0, btns = null;
    S.questions.forEach(function (q, i) {
      if (q.sec !== curSec) {              // mỗi phần một hàng nút, đánh số lại từ Câu 1
        curSec = q.sec;
        var wrap = el('div', 'secnav');
        wrap.appendChild(el('div', 'sectitle', 'Phần ' + q.sec + '. ' + q.sec_name));
        btns = el('div', 'btns'); wrap.appendChild(btns); nav.appendChild(wrap);
      }
      var b = el('button', '', String(q.no)); b.type = 'button'; b.title = 'Phần ' + q.sec + ' · Câu ' + q.no;
      b.addEventListener('click', function () { renderQ(i); });
      btns.appendChild(b);
    });
  }
  function updateNav() {
    $$('#qnav button').forEach(function (b, i) {
      var q = S.questions[i], v = S.answers[q.id];
      var partial = q.type === 'tfgroup' && !isAnswered(q) && !!v && typeof v === 'object' && Object.keys(v).length > 0;
      b.className = (isAnswered(q) ? 'done' : (partial ? 'part' : '')) + (i === S.cur ? ' cur' : '');
    });
  }
  function updateProgress() {
    document.getElementById('progress').textContent = 'Đã làm ' + answeredCount() + '/' + S.questions.length + ' câu';
    updateNav();
  }

  function setAnswer(q, v) {
    var emptyObj = v !== null && typeof v === 'object' && !Array.isArray(v) && Object.keys(v).length === 0;
    if (v === null || v === undefined || v === '' || emptyObj || (Array.isArray(v) && !v.length)) { delete S.answers[q.id]; }
    else { S.answers[q.id] = v; }
    updateProgress(); markDirty();
  }

  function renderQ(i) {
    S.cur = i;
    var q = S.questions[i], body = document.getElementById('qbody');
    body.innerHTML = '';
    var banner = el('div', 'secbanner');
    banner.appendChild(el('b', '', 'Phần ' + q.sec + '. ' + q.sec_name));
    if (q.sec_hint) { banner.appendChild(el('span', '', q.sec_hint)); }
    body.appendChild(banner);
    body.appendChild(el('div', 'qtext', 'Câu ' + q.no + '. ' + q.content));
    if (q.image) {
      var img = el('img'); img.src = q.image; img.alt = 'Hình minh họa'; img.draggable = false; body.appendChild(img);
    }
    if (q.type === 'tfgroup') {
      body.appendChild(el('div', 'small muted mb', '(Với mỗi ý, hãy chọn Đúng hoặc Sai)'));
      q.options.forEach(function (o, k) {
        var row = el('div', 'tfrow');
        row.appendChild(el('div', 'tftext', 'abcdef'.charAt(k) + ') ' + o.text));
        var btns = el('div', 'tfbtns');
        var pairs = [];
        [[1, 'Đúng'], [0, 'Sai']].forEach(function (pair) {
          var lab = el('label', 'tfopt');
          var inp3 = el('input'); inp3.type = 'radio'; inp3.name = 'tf_' + q.id + '_' + o.oid; inp3.value = String(pair[0]);
          var curObj = (S.answers[q.id] && typeof S.answers[q.id] === 'object') ? S.answers[q.id] : {};
          inp3.checked = curObj[String(o.oid)] === pair[0];
          lab.classList.toggle('sel', inp3.checked);
          lab.appendChild(inp3); lab.appendChild(document.createTextNode(pair[1]));
          inp3.addEventListener('change', function () {
            var obj = {};
            var prev = S.answers[q.id];
            if (prev && typeof prev === 'object') { Object.keys(prev).forEach(function (kk) { obj[kk] = prev[kk]; }); }
            obj[String(o.oid)] = pair[0];
            setAnswer(q, obj);
            pairs.forEach(function (pp) { pp[0].classList.toggle('sel', pp[1].checked); });
          });
          pairs.push([lab, inp3]);
          btns.appendChild(lab);
        });
        row.appendChild(btns);
        body.appendChild(row);
      });
    } else if (q.type === 'short') {
      var inp = el('input'); inp.type = 'text'; inp.maxLength = 500; inp.autocomplete = 'off';
      inp.setAttribute('autocapitalize', 'off'); inp.spellcheck = false;
      inp.placeholder = 'Nhập đáp án của bạn';
      inp.value = typeof S.answers[q.id] === 'string' ? S.answers[q.id] : '';
      inp.addEventListener('input', function () { setAnswer(q, inp.value.trim() === '' ? '' : inp.value); });
      body.appendChild(inp);
    } else {
      var multiple = q.type === 'multiple';
      if (multiple) { body.appendChild(el('div', 'small muted mb', '(Chọn tất cả đáp án đúng)')); }
      var cur = S.answers[q.id];
      var labels = [];
      q.options.forEach(function (o, k) {
        var lab = el('label', 'opt');
        var inp2 = el('input'); inp2.type = multiple ? 'checkbox' : 'radio'; inp2.name = 'ans'; inp2.value = String(o.oid);
        inp2.checked = multiple ? (Array.isArray(cur) && cur.indexOf(o.oid) >= 0) : (cur === o.oid);
        var txt = el('span', 'txt', (q.type === 'truefalse' ? '' : 'ABCDEF'.charAt(k) + '. ') + o.text);
        lab.appendChild(inp2); lab.appendChild(txt);
        lab.classList.toggle('sel', inp2.checked);
        inp2.addEventListener('change', function () {
          if (multiple) {
            var vals = [];
            $$('input', body).forEach(function (x) { if (x.checked) { vals.push(parseInt(x.value, 10)); } });
            setAnswer(q, vals);
          } else {
            setAnswer(q, o.oid);
          }
          labels.forEach(function (pair) { pair[0].classList.toggle('sel', pair[1].checked); });
        });
        labels.push([lab, inp2]);
        body.appendChild(lab);
      });
    }
    var inSec = S.questions.filter(function (x) { return x.sec === q.sec; }).length;
    document.getElementById('qpos').textContent = 'Phần ' + q.sec + ' · Câu ' + q.no + '/' + inSec;
    document.getElementById('btn-prev').disabled = i === 0;
    document.getElementById('btn-next').disabled = i === S.questions.length - 1;
    updateNav();
    window.scrollTo(0, 0);
  }

  document.getElementById('btn-prev').addEventListener('click', function () { if (S.cur > 0) { renderQ(S.cur - 1); } });
  document.getElementById('btn-next').addEventListener('click', function () { if (S.cur < S.questions.length - 1) { renderQ(S.cur + 1); } });

  /* ---------- lưu bài tự động ---------- */
  var saveTimer = null, saving = false, dirty = false;
  function setSave(t) { document.getElementById('savestate').textContent = t; }
  function markDirty() {
    dirty = true; setSave('Đang lưu...');
    clearTimeout(saveTimer); saveTimer = setTimeout(flushSave, 500);
  }
  function flushSave() {
    if (S.finished || S.submitting) { return; }
    if (saving) { saveTimer = setTimeout(flushSave, 300); return; }
    if (!dirty) { return; }
    saving = true; dirty = false;
    api('/api/save', { body: { room: ROOM, token: S.token, answers: S.answers } }).then(function (r) {
      saving = false; setClock(r.server_now);
      if (r.finished || r.expired) { forceFinish(); return; }
      if (r.deadline) { S.deadline = r.deadline; }
      setSave(dirty ? 'Đang lưu...' : 'Đã lưu ✓');
      if (dirty) { flushSave(); }
    }).catch(function (e) {
      saving = false;
      if (e.status === 401) { handleAuthLost(); return; }
      dirty = true; setSave('Mất kết nối — đang thử lại...');
      clearTimeout(saveTimer); saveTimer = setTimeout(flushSave, 3000);
    });
  }

  function syncNow() {
    if (S.finished || !S.token) { return; }
    api('/api/sync', { body: { room: ROOM, token: S.token } }).then(function (r) {
      setClock(r.server_now);
      if (r.deadline) { S.deadline = r.deadline; }
      if (r.status !== 'in_progress') { forceFinish(); }
    }).catch(function (e) { if (e.status === 401) { handleAuthLost(); } });
  }

  /* ---------- nộp bài ---------- */
  document.getElementById('btn-submit').addEventListener('click', function () {
    var left = S.questions.length - answeredCount();
    var body = document.getElementById('confirm-body'); body.innerHTML = '';
    body.appendChild(el('p', '', 'Bạn đã làm ' + answeredCount() + '/' + S.questions.length + ' câu.'));
    if (left > 0) {
      body.appendChild(el('p', '', 'Còn ' + left + ' câu chưa trả lời đầy đủ:'));
      var ul = el('ul'), count = {}, order = [];
      S.questions.forEach(function (q) {
        if (isAnswered(q)) { return; }
        if (!count[q.sec]) { count[q.sec] = { n: 0, name: q.sec_name }; order.push(q.sec); }
        count[q.sec].n++;
      });
      order.forEach(function (k) { ul.appendChild(el('li', '', 'Phần ' + k + '. ' + count[k].name + ': ' + count[k].n + ' câu')); });
      body.appendChild(ul);
    }
    body.appendChild(el('p', '', 'Sau khi nộp bạn không thể sửa bài.'));
    openModal('modal-confirm');
  });
  document.getElementById('confirm-no').addEventListener('click', function () { closeModal('modal-confirm'); });
  document.getElementById('confirm-yes').addEventListener('click', function () { closeModal('modal-confirm'); submitExam(false); });

  function submitExam(auto) {
    if (S.submitting || S.finished) { return; }
    S.submitting = true; monitoring = false;
    clearTimeout(saveTimer);
    document.getElementById('btn-submit').disabled = true;
    setSave('Đang nộp bài...');
    doSubmit(auto);
  }
  function doSubmit(auto) {
    api('/api/submit', { body: { room: ROOM, token: S.token, answers: S.answers } }).then(handlePayload).catch(function (e) {
      if (e.status === 401) { handleAuthLost(); return; }
      if (auto) { setTimeout(function () { doSubmit(true); }, 2000); return; }
      S.submitting = false; monitoring = true;
      document.getElementById('btn-submit').disabled = false;
      setSave('');
      toast('Chưa nộp được bài: ' + errMsg(e) + ' Hãy thử lại.', 'err');
    });
  }
  /* máy chủ đã thu bài (cưỡng chế / hết giờ / đóng phòng): lấy kết quả cuối cùng */
  function forceFinish() {
    if (S.finished) { return; }
    S.submitting = true; monitoring = false;
    clearTimeout(saveTimer);
    doSubmit(true);
  }

  function stopAll() {
    monitoring = false; lockdown = false; wantFs = false; S.started = false;
    clearInterval(timerId); clearInterval(syncId); clearInterval(retryId); clearTimeout(saveTimer);
    clearInterval(devtoolsId); clearInterval(wmId); clearInterval(screenId); clearTimeout(keysTimer);
    removeWatermark(); curtainClear();
    if (bc) { try { bc.close(); } catch (e) { /* bỏ qua */ } bc = null; }
    window.onbeforeunload = null;
    closeModal('modal-warn'); closeModal('modal-confirm');
    exitFs();
    if (socket) { try { socket.disconnect(); } catch (e) { /* bỏ qua */ } socket = null; }
    document.getElementById('netbar').classList.add('hidden');
  }

  function handleAuthLost() {
    if (S.finished) { return; }
    S.finished = true; stopAll(); lsDel(TOKEN_KEY);
    showError('Phiên làm bài đã bị đặt lại',
      'Giám thị đã đặt lại phiên làm bài của bạn hoặc phiên không còn hiệu lực. Hãy nhập lại Mã số để tiếp tục bài làm đang dở.', true);
  }

  /* =====================================================================
   *  3. GIÁM SÁT CHỐNG GIAN LẬN
   * ===================================================================== */
  function newId() {
    try { if (window.crypto && crypto.randomUUID) { return crypto.randomUUID(); } } catch (e) { /* bỏ qua */ }
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
  }
  function isEditable(t) { return t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA'); }

  function updateGuard() {
    var g = document.getElementById('guard');
    if (S.violations > 0) { g.textContent = '⚠ Cảnh báo ' + S.violations + '/' + S.maxViol; g.classList.add('off'); }
    else { g.textContent = '● Đang giám sát'; g.classList.remove('off'); }
  }

  function leave(type) {
    if (!monitoring || S.finished) { return; }
    var now = Date.now();
    if (episode) {                      // gộp tín hiệu liền kề, nâng lên loại cụ thể hơn nếu có
      if (PRIO[type] > PRIO[episode.type] && now - episode.t0 < DEBOUNCE_MS) {
        episode.type = type; enqueue('refine', episode.eid, { type: type });
      }
      return;
    }
    if (lastEnd && now - lastEnd < DEBOUNCE_MS) { return; }
    episode = { eid: newId(), type: type, t0: now };
    curtain('away', true);              // ẩn nội dung ngay khi rời trang: không đọc đề được từ cửa sổ khác
    enqueue('add', episode.eid, { type: type });
    if (type === 'fullscreen_exit') { showWarning(type); }
  }

  /* vi phạm tức thời (không có khái niệm "quay lại"): chụp màn hình, DevTools, sao chép... */
  function instant(type) {
    if (!monitoring || S.finished) { return; }
    var now = Date.now(), gap = INSTANT_GAP[type] || 3000;
    if (lastInstant[type] && now - lastInstant[type] < gap) { return; }
    lastInstant[type] = now;
    curtain('alert', true);
    enqueue('add', newId(), { type: type });
    showWarning(type);
  }

  function tryReturn() {
    if (!episode || episode.type === 'fullscreen_exit') { return; }
    if (document.hidden || !document.hasFocus()) { return; }
    endEpisode(false);
  }

  function endEpisode(silent) {
    var ep = episode;
    if (!ep) { return; }
    episode = null; lastEnd = Date.now();
    enqueue('return', ep.eid, { duration: Math.round((lastEnd - ep.t0) / 100) / 10 });
    if (!silent) { showWarning(ep.type); }
  }

  function renderWarn() {
    var body = document.getElementById('warn-body'); body.innerHTML = '';
    var p1 = el('p'); p1.appendChild(el('b', '', 'Hệ thống đã ghi nhận: ')); p1.appendChild(document.createTextNode(VLABEL[S.lastType] || ''));
    body.appendChild(p1);
    var cnt = S.violations > 0 ? String(S.violations) : '…';
    var p2 = el('p'); p2.appendChild(document.createTextNode('Đây là lần cảnh báo thứ '));
    p2.appendChild(el('b', '', cnt + '/' + S.maxViol)); p2.appendChild(document.createTextNode('. Giám thị đã được thông báo.'));
    body.appendChild(p2);
    if (S.violations > S.maxViol) {
      body.appendChild(el('p', '', S.enforce === 'force'
        ? 'Bạn đã vượt quá số lần cảnh báo cho phép. Bài làm của bạn sẽ bị thu ngay.'
        : 'Bạn đã vượt quá số lần cảnh báo cho phép. Bài làm bị đánh dấu vi phạm nghiêm trọng và giám thị sẽ xem xét.'));
    } else if (S.violations > 0) {
      var rem = S.maxViol - S.violations;
      body.appendChild(el('p', '', rem > 0 ? 'Bạn còn ' + rem + ' lần cảnh báo trước khi bị xử lý.'
        : 'Đây là lần cảnh báo cuối cùng. Lần vi phạm tiếp theo sẽ bị xử lý.'));
    }
    body.appendChild(el('p', 'small muted', 'Vui lòng giữ nguyên màn hình bài thi cho đến khi nộp bài.'));
  }
  function showWarning(type) { S.lastType = type; renderWarn(); openModal('modal-warn'); }

  document.getElementById('warn-ok').addEventListener('click', function () {
    closeModal('modal-warn');
    curtain('away', false); curtain('alert', false);
    if (wantFs && !isFs() && fsSupported()) { reqFs(); }
    if (episode && episode.type === 'fullscreen_exit') { endEpisode(true); }
  });
  document.getElementById('info-ok').addEventListener('click', function () { closeModal('modal-info'); });
  document.getElementById('guard').addEventListener('click', function () {
    if (lockdown && fsSupported() && !isFs()) { reqFs(); }     // bật lại toàn màn hình khi bị mất (sau khi tải lại trang)
  });

  /* ---------- hàng đợi gửi sự kiện giám sát: WebSocket trước, HTTP dự phòng, chống trùng bằng eid ---------- */
  function enqueue(op, eid, extra) {
    var item = { op: op, eid: eid, extra: extra || {}, t: Date.now(), inflight: 0 };
    queue.push(item);
    persistQueue();
    sendItem(item);
  }

  function sendItem(item) {
    if (S.finished && !S.token) { return; }
    if (item.inflight && Date.now() - item.inflight < 5000) { return; }
    if (item.op !== 'add') {            // 'return' và 'refine' phải đợi bản ghi 'add' tương ứng được xác nhận
      for (var i = 0; i < queue.length; i++) { if (queue[i].op === 'add' && queue[i].eid === item.eid) { return; } }
    }
    item.inflight = Date.now();
    var payload = { room: ROOM, token: S.token, eid: item.eid };
    Object.keys(item.extra).forEach(function (k) { payload[k] = item.extra[k]; });
    if (item.op === 'add') { payload.ago_ms = Date.now() - item.t; }
    var evName = { add: 'violation', 'return': 'violation_return', refine: 'violation_refine' }[item.op];

    function ok(res) {
      if (!res) { item.inflight = 0; return; }
      queue = queue.filter(function (x) { return x !== item; });
      persistQueue();
      if (item.op === 'add' && res.ok && typeof res.count === 'number' && !res.info) { onViolationAck(res); }
      if (res.ok === false && res.error === 'auth') { handleAuthLost(); return; }
      queue.slice().forEach(sendItem);
    }
    function viaHttp() {
      payload.op = item.op;
      fetch('/api/violation', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload), keepalive: true })
        .then(function (r) { return r.json(); }).then(ok).catch(function () { item.inflight = 0; });
    }
    if (socket && socket.connected) {
      socket.timeout(3000).emit(evName, payload, function (err, res) { if (err || !res) { viaHttp(); } else { ok(res); } });
    } else { viaHttp(); }
  }

  function onViolationAck(res) {
    S.violations = res.count; S.maxViol = res.max;
    updateGuard();
    if (!document.getElementById('modal-warn').classList.contains('show')) { /* chưa hiện hộp thoại: cập nhật sau */ }
    else { renderWarn(); }
    if (res.action === 'force') { setTimeout(forceFinish, 400); }
  }

  /* ---------- bộ lắng nghe sự kiện ---------- */
  function installGuards() {
    if (guardsInstalled) { return; }
    guardsInstalled = true;

    document.addEventListener('visibilitychange', function () {
      if (document.hidden) { leave('tab_switch'); }
      else { syncNow(); tryReturn(); }
    });
    window.addEventListener('blur', function () { leave('window_blur'); });
    window.addEventListener('focus', tryReturn);
    window.addEventListener('pageshow', tryReturn);
    function onFs() {
      if (isFs()) { wantFs = true; }
      else if (wantFs && monitoring) { leave('fullscreen_exit'); }
    }
    document.addEventListener('fullscreenchange', onFs);
    document.addEventListener('webkitfullscreenchange', onFs);

    ['copy', 'cut', 'paste', 'contextmenu', 'dragstart', 'selectstart'].forEach(function (ev) {
      document.addEventListener(ev, function (e) {
        if (!lockdown) { return; }
        if (ev === 'selectstart' && isEditable(e.target)) { return; }
        e.preventDefault();
        if (ev === 'copy' || ev === 'cut' || ev === 'paste') { instant('copy_attempt'); }
      }, true);
    });

    function clearClipboard() {
      try { navigator.clipboard.writeText(' '); } catch (er) { /* bỏ qua */ }
    }
    function screenshotKey(e) {
      e.preventDefault();
      curtainBriefly('keys', 2500);
      clearClipboard();
      instant('screenshot');
    }
    document.addEventListener('keydown', function (e) {
      if (!lockdown) { return; }
      var k = (e.key || '').toLowerCase(), code = e.code || '';
      var L = code.indexOf('Key') === 0 ? code.slice(3).toLowerCase() : k;    // chữ cái thật của phím, bất kể bố cục bàn phím/IME
      var mod = e.ctrlKey || e.metaKey;

      // Chụp màn hình: PrintScreen, Alt+PrintScreen, Win+Shift+S, Cmd+Shift+3/4/5/6
      if (k === 'printscreen' || code === 'PrintScreen') { screenshotKey(e); return; }
      if (e.metaKey && e.shiftKey) {
        curtainBriefly('keys', 2500);                  // che nội dung ngay khi giữ Win/Cmd + Shift, trước cả khi bấm phím thứ ba
        if (L === 's' || code === 'Digit3' || code === 'Digit4' || code === 'Digit5' || code === 'Digit6') { screenshotKey(e); return; }
      }
      // In trang
      if (mod && L === 'p') { e.preventDefault(); instant('screenshot'); return; }
      // Sao chép / cắt / dán
      if (mod && (L === 'c' || L === 'x' || L === 'v') && !(e.shiftKey && L === 'c' && e.ctrlKey)) {
        e.preventDefault(); instant('copy_attempt'); return;
      }
      if (mod && (L === 's' || L === 'u')) { e.preventDefault(); return; }
      if (mod && L === 'a' && !isEditable(e.target)) { e.preventDefault(); return; }
      // Công cụ nhà phát triển
      if (k === 'f12' || code === 'F12' || (mod && e.shiftKey && (L === 'i' || L === 'j' || L === 'c')) ||
          (e.metaKey && e.altKey && (L === 'i' || L === 'j' || L === 'c'))) {
        e.preventDefault(); instant('devtools'); return;
      }
    }, true);
    document.addEventListener('keyup', function (e) {
      if (!lockdown) { return; }
      if ((e.key || '').toLowerCase() === 'printscreen' || e.code === 'PrintScreen') {   // Windows chỉ gửi keyup cho PrintScreen
        curtainBriefly('keys', 2500); try { navigator.clipboard.writeText(' '); } catch (er) { /* bỏ qua */ }
        instant('screenshot');
      }
    }, true);
    window.addEventListener('beforeprint', function () { if (lockdown) { curtain('print', true); instant('screenshot'); } });
    window.addEventListener('afterprint', function () { curtain('print', false); });
  }

  /* =====================================================================
   *  4. SOCKET.IO
   * ===================================================================== */
  function connectSocket() {
    if (socket) { return; }
    if (typeof io !== 'function') { return; }     // thư viện không tải được: vẫn dùng HTTP dự phòng
    socket = io({ reconnection: true, reconnectionDelay: 500, reconnectionDelayMax: 3000 });
    socket.on('connect', function () {
      netText(true);
      socket.emit('student_join', { room: ROOM, token: S.token }, function (res) {
        if (res && res.ok === false && res.error === 'auth') { handleAuthLost(); return; }
        queue.slice().forEach(function (it) { it.inflight = 0; sendItem(it); });
      });
    });
    socket.on('disconnect', function () { netText(false); });
    socket.on('connect_error', function () { netText(false); });
    socket.on('message', function (d) { showInfo('Thông báo từ giám thị', d && d.text ? d.text : ''); });
    socket.on('time_update', function (d) {
      setClock(d.server_now); S.deadline = d.deadline;
      toast('Giám thị đã cộng thêm ' + d.minutes + ' phút cho bạn.', 'ok');
    });
    socket.on('force_submit', function () { forceFinish(); });
    socket.on('kicked', function () { handleAuthLost(); });
  }

  /* =====================================================================
   *  5. KẾT QUẢ
   * ===================================================================== */
  function showResult(p) {
    S.finished = true; stopAll();
    lsDel(QUEUE_KEY);
    clearTimeout(pollId);
    var r = p.result, box = document.getElementById('screen-result');
    box.innerHTML = '';
    var head = el('div', 'head');
    head.appendChild(el('div', 'small', 'Phòng thi ' + ROOM));
    head.appendChild(el('h1', '', p.exam.title));
    head.appendChild(el('div', '', p.student.name + ' · ' + p.student.code));
    box.appendChild(head);

    if (r.reason && r.reason !== 'manual') {
      box.appendChild(el('div', 'alert warn', 'Bài làm đã được thu: ' + r.reason_label + '.'));
    }
    if (r.flagged) {
      box.appendChild(el('div', 'alert err', 'Bài làm bị đánh dấu vi phạm nghiêm trọng (' + r.violations + ' lần cảnh báo). Giám thị sẽ xem xét kết quả.'));
    }

    var card = el('div', 'card center');
    if (!r.published) {
      card.appendChild(el('h2', '', '✅ Đã nộp bài'));
      card.appendChild(el('p', 'muted', r.message));
      card.appendChild(el('p', 'small muted', 'Bạn làm được ' + r.answered + '/' + r.total_questions + ' câu. Trang sẽ tự cập nhật khi kết quả được công bố.'));
      box.appendChild(card);
      show('result');
      pollId = setTimeout(pollResult, 8000);
      return;
    }
    card.appendChild(el('div', 'muted small', 'Điểm của bạn'));
    var sc = el('div', 'result-score', fmtScore(r.score));
    var sub = el('span', 'muted', ' / ' + fmtScore(r.scale)); sub.style.fontSize = '1.2rem';
    sc.appendChild(sub);
    card.appendChild(sc);
    card.appendChild(el('p', 'muted', 'Trả lời đúng ' + r.correct + '/' + r.total_questions + ' câu'));
    box.appendChild(card);

    if (r.details) {
      var h = el('h2', '', 'Chi tiết bài làm'); h.style.marginTop = '18px'; box.appendChild(h);
      var lastSec = 0;
      r.details.forEach(function (d, i) {
        if (d.sec !== lastSec) { lastSec = d.sec; box.appendChild(el('div', 'secres', 'Phần ' + d.sec + '. ' + d.sec_name)); }
        var q = el('div', 'rq ' + (d.correct ? 'ok' : ((d.answered || (d.statements && d.right_count > 0)) ? 'bad' : 'skip')));
        var title = el('div', 'pre');
        title.appendChild(el('b', '', 'Câu ' + d.no + '. '));
        title.appendChild(document.createTextNode(d.content));
        q.appendChild(title);
        if (d.image) { var im = el('img'); im.src = d.image; im.alt = ''; im.style.maxWidth = '240px'; im.style.display = 'block'; im.style.margin = '6px 0'; q.appendChild(im); }
        if (d.statements) {
          d.statements.forEach(function (x, k) {
            var cls = 'ro ' + (x.right ? 'c' : 'w');
            var mine = x.chosen === 1 ? 'Đúng' : (x.chosen === 0 ? 'Sai' : '(bỏ trống)');
            var key = x.correct === 1 ? 'Đúng' : 'Sai';
            q.appendChild(el('div', cls, 'abcdef'.charAt(k) + ') ' + x.text + '  → Bạn chọn: ' + mine + (x.right ? ' ✓' : ' ✗ (đáp án: ' + key + ')')));
          });
        } else if (d.options) {
          d.options.forEach(function (o, k) {
            var cls = 'ro' + (o.correct ? ' c' : (o.chosen ? ' w' : ''));
            var mark = (o.chosen ? ' ← bạn chọn' : '') + (o.correct ? ' ✓' : '');
            q.appendChild(el('div', cls, (d.type === 'truefalse' ? '' : 'ABCDEF'.charAt(k) + '. ') + o.text + mark));
          });
        } else {
          q.appendChild(el('div', 'ro ' + (d.correct ? 'c' : 'w'), 'Bạn trả lời: ' + (d.given || '(bỏ trống)')));
          if (!d.correct) { q.appendChild(el('div', 'ro c', 'Đáp án đúng: ' + d.accepted.join('  |  '))); }
        }
        var verdict = d.statements ? ('Đúng ' + d.right_count + '/' + d.statements.length + ' ý')
          : (d.correct ? 'Đúng' : (d.answered ? 'Sai' : 'Bỏ trống'));
        q.appendChild(el('div', 'small muted', verdict + ' · ' + fmtScore(d.earned) + '/' + fmtScore(d.points) + ' điểm gốc'));
        box.appendChild(q);
      });
    }
    box.appendChild(el('p', 'center muted small mt', 'Bạn có thể đóng trang này.'));
    show('result');
  }

  function pollResult() {
    if (!S.token) { return; }
    api('/api/resume', { body: { room: ROOM, token: S.token } }).then(function (p) {
      if (p.state === 'submitted') { showResult(p); }
    }).catch(function (e) {
      if (e.status === 401) { return; }
      pollId = setTimeout(pollResult, 8000);
    });
  }

  init();
})();
