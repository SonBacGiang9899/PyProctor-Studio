/* Màn hình giám sát thời gian thực của giáo viên */
(function () {
  'use strict';
  var boot = JSON.parse(document.getElementById('boot').textContent);
  var SID = boot.session_id;
  var students = new Map();
  var rowEls = new Map();
  var offset = 0;                       // (giờ máy chủ - giờ máy này), tính bằng giây
  var tbody = document.getElementById('rows');
  var BLINK_SECS = 10;
  var closed = false;

  function serverNow() { return Date.now() / 1000 + offset; }
  function setServerNow(sn) { if (typeof sn === 'number') { offset = sn - Date.now() / 1000; } }

  /* ---------- âm thanh cảnh báo ---------- */
  var actx = null, soundOn = false;
  function enableSound() {
    try {
      actx = actx || new (window.AudioContext || window.webkitAudioContext)();
      if (actx.state === 'suspended') { actx.resume(); }
      soundOn = true;
      document.getElementById('btn-sound').textContent = '🔊 Âm thanh cảnh báo: BẬT';
    } catch (e) { soundOn = false; }
  }
  function beep() {
    if (!soundOn || !actx) { return; }
    [0, 0.28].forEach(function (d) {
      try {
        var o = actx.createOscillator(), g = actx.createGain();
        o.type = 'square'; o.frequency.value = 880; g.gain.value = 0.12;
        o.connect(g); g.connect(actx.destination);
        o.start(actx.currentTime + d); o.stop(actx.currentTime + d + 0.18);
      } catch (e) { /* bỏ qua */ }
    });
  }
  document.getElementById('btn-sound').addEventListener('click', function () {
    if (soundOn) {
      soundOn = false; this.textContent = '🔇 Bật âm thanh cảnh báo';
    } else { enableSound(); beep(); }
  });

  /* ---------- hiển thị một dòng thí sinh ---------- */
  function rowClass(s) {
    if (s.status !== 'in_progress') { return 'r-done'; }
    if (s.last_violation_at && serverNow() - s.last_violation_at < BLINK_SECS) { return 'r-alert'; }
    if (!s.online) { return 'r-off'; }
    if (s.violations > 0) { return 'r-warn'; }
    return 'r-ok';
  }

  function statusBadges(s) {
    var h = '';
    if (s.status !== 'in_progress') {
      h += '<span class="badge b-info">Đã nộp</span>';
      if (s.reason_label && s.reason !== 'manual') { h += ' <span class="badge b-gray">' + esc(s.reason_label) + '</span>'; }
    } else if (!s.online) {
      h += '<span class="badge b-gray">Mất kết nối</span>';
    } else if (s.violations > 0) {
      h += '<span class="badge b-warn">Có cảnh báo</span>';
    } else {
      h += '<span class="badge b-ok">Bình thường</span>';
    }
    if (s.flagged) { h += ' <span class="badge b-danger">Vi phạm nghiêm trọng</span>'; }
    return h;
  }

  function rowHtml(s) {
    var pct = s.total ? Math.round(s.answered * 100 / s.total) : 0;
    var running = s.status === 'in_progress';
    var remain = running ? '<span class="cd" data-cd="' + s.id + '">--:--</span>'
      : '<b>' + (s.score === null || s.score === undefined ? '–' : esc(s.score)) + ' điểm</b>';
    var vcls = s.violations === 0 ? 'b-gray' : (s.violations > s.max ? 'b-danger' : 'b-warn');
    var acts = '<button class="btn sm secondary" data-act="logs" data-id="' + s.id + '">Nhật ký</button>';
    if (running) {
      acts += '<button class="btn sm secondary" data-act="msg" data-id="' + s.id + '">Nhắn</button>' +
        '<button class="btn sm secondary" data-act="time" data-id="' + s.id + '">+ Giờ</button>' +
        '<button class="btn sm warn" data-act="force" data-id="' + s.id + '">Thu bài</button>' +
        '<button class="btn sm secondary" data-act="release" data-id="' + s.id + '" title="Cho phép đăng nhập lại bằng thiết bị khác">Mở khóa</button>';
    }
    return '<td><b>' + esc(s.code) + '</b></td>' +
      '<td>' + esc(s.name) + (s.klass ? '<div class="muted small">' + esc(s.klass) + '</div>' : '') + '</td>' +
      '<td class="nowrap">' + fmtClock(s.joined_at) + '</td>' +
      '<td><div class="bar"><i style="width:' + pct + '%"></i></div><div class="small muted">' + s.answered + '/' + s.total + ' câu</div></td>' +
      '<td class="nowrap">' + remain + '</td>' +
      '<td><span class="badge ' + vcls + '">' + s.violations + '/' + s.max + '</span></td>' +
      '<td>' + statusBadges(s) + '</td>' +
      '<td><div class="btn-grp">' + acts + '</div></td>';
  }

  function matchesFilter(s) {
    var q = (document.getElementById('search').value || '').trim().toLowerCase();
    if (!q) { return true; }
    return (s.code + ' ' + s.name + ' ' + s.klass).toLowerCase().indexOf(q) >= 0;
  }

  function upsertRow(s) {
    var prev = students.get(s.id);
    // Không để dữ liệu cũ (đến muộn) ghi đè dữ liệu mới hơn: bài đã nộp là trạng thái cuối.
    if (prev && prev.status !== 'in_progress' && s.status === 'in_progress') { return; }
    students.set(s.id, s);
    var tr = rowEls.get(s.id);
    if (!tr) {
      tr = document.createElement('tr');
      rowEls.set(s.id, tr);
      tbody.appendChild(tr);
    }
    tr.innerHTML = rowHtml(s);
    tr.className = rowClass(s);
    tr.style.display = matchesFilter(s) ? '' : 'none';
    updateStats();
    tick();
  }

  function updateStats() {
    var total = 0, ok = 0, warn = 0, done = 0;
    students.forEach(function (s) {
      total++;
      if (s.status !== 'in_progress') { done++; }
      else if (s.violations > 0) { warn++; }
      else { ok++; }
    });
    document.getElementById('st-total').textContent = total;
    document.getElementById('st-ok').textContent = ok;
    document.getElementById('st-warn').textContent = warn;
    document.getElementById('st-done').textContent = done;
    document.getElementById('empty').style.display = total ? 'none' : '';
  }

  function tick() {
    var now = serverNow();
    students.forEach(function (s, id) {
      var tr = rowEls.get(id);
      if (!tr) { return; }
      var cls = rowClass(s);
      if (tr.className !== cls) { tr.className = cls; }
      if (s.status === 'in_progress') {
        var el = tr.querySelector('[data-cd]');
        if (el) {
          var rem = s.deadline - now;
          el.textContent = fmtSecs(rem);
          el.classList.toggle('low', rem < 60);
        }
      }
    });
  }
  setInterval(tick, 1000);

  document.getElementById('search').addEventListener('input', function () {
    students.forEach(function (s, id) { rowEls.get(id).style.display = matchesFilter(s) ? '' : 'none'; });
  });

  /* ---------- cảnh báo nổi ---------- */
  function showAlert(a) {
    var box = document.getElementById('alerts');
    var el = document.createElement('div');
    var txt;
    if (a.kind === 'duplicate') {
      el.className = 'alert-bar dup';
      txt = '⚠ ' + a.name + ' (' + a.code + ') bị thử đăng nhập trùng mã số từ một thiết bị khác.';
    } else if (a.kind === 'note') {
      el.className = 'alert-bar dup';
      txt = 'ℹ ' + a.name + ' (' + a.code + ') — ' + a.label;
    } else {
      el.className = 'alert-bar';
      txt = '🚨 ' + a.name + ' (' + a.code + ') — ' + a.label + ' · lần ' + a.count + '/' + a.max;
      if (a.exceeded) {
        txt += a.action === 'force' ? ' · VƯỢT NGƯỠNG: đã cưỡng chế thu bài' : ' · VƯỢT NGƯỠNG: đã đánh dấu vi phạm nghiêm trọng';
      }
    }
    var span = document.createElement('span'); span.textContent = txt;
    var x = document.createElement('button'); x.type = 'button'; x.textContent = '✕'; x.title = 'Ẩn';
    x.addEventListener('click', function () { if (el.parentNode) { el.parentNode.removeChild(el); } });
    el.appendChild(span); el.appendChild(x);
    box.insertBefore(el, box.firstChild);
    while (box.children.length > 4) { box.removeChild(box.lastChild); }
    setTimeout(function () { if (el.parentNode) { el.parentNode.removeChild(el); } }, 20000);
    if (a.kind !== 'note') { beep(); }
  }

  /* ---------- đồng bộ trạng thái ---------- */
  var STATE_BADGES = {
    open: ['Đang mở', 'b-ok'], scheduled: ['Hẹn giờ mở', 'b-info'],
    entry_closed: ['Đã khóa cửa vào', 'b-warn'], closed: ['Đã đóng', 'b-gray']
  };
  function applySessionState(st) {
    var b = document.getElementById('room-state');
    var info = STATE_BADGES[st] || STATE_BADGES.open;
    b.textContent = info[0]; b.className = 'badge ' + info[1];
    closed = (st === 'closed');
    document.getElementById('btn-close').style.display = closed ? 'none' : '';
  }

  function fetchState() {
    return api('/api/teacher/session/' + SID + '/state', { method: 'GET' }).then(function (d) {
      setServerNow(d.server_now);
      d.students.forEach(upsertRow);
      applySessionState(d.session.state);
    }).catch(function () { /* thử lại ở lần sau */ });
  }

  var socket = io();
  socket.on('connect', function () {
    document.getElementById('conn').textContent = '';
    socket.emit('monitor_join', { session_id: SID }, function (res) {
      if (res && res.ok) { setServerNow(res.server_now); }
      fetchState();
    });
  });
  socket.on('disconnect', function () { document.getElementById('conn').textContent = '(mất kết nối máy chủ, đang thử lại...)'; });
  socket.on('student_update', function (row) { upsertRow(row); });
  socket.on('alert', showAlert);
  socket.on('session_closed', function () { fetchState(); });
  setInterval(fetchState, 5000);
  fetchState();

  /* ---------- thao tác ---------- */
  var pending = null;   // {kind, id}

  function confirmDo(title, text, fn) {
    document.getElementById('cf-title').textContent = title;
    document.getElementById('cf-text').textContent = text;
    var yes = document.getElementById('cf-yes');
    var clone = yes.cloneNode(true);
    yes.parentNode.replaceChild(clone, yes);
    clone.addEventListener('click', function () {
      closeModal('m-confirm');
      fn();
    });
    openModal('m-confirm');
  }

  function post(url, body, okMsg) {
    return api(url, { body: body || {} }).then(function (d) { if (okMsg) { toast(okMsg, 'ok'); } return d; })
      .catch(function (e) { toast(e.message, 'err'); });
  }

  tbody.addEventListener('click', function (e) {
    var b = e.target.closest ? e.target.closest('[data-act]') : null;
    if (!b) { return; }
    var id = parseInt(b.getAttribute('data-id'), 10);
    var s = students.get(id);
    if (!s) { return; }
    var act = b.getAttribute('data-act');
    if (act === 'logs') {
      api('/api/teacher/submission/' + id + '/logs', { method: 'GET' }).then(function (d) {
        document.getElementById('logs-title').textContent = 'Nhật ký vi phạm — ' + d.name + ' (' + d.code + ')';
        var body = document.getElementById('logs-body');
        body.innerHTML = d.logs.map(function (l, i) {
          return '<tr><td>' + (i + 1) + '</td><td class="nowrap">' + esc(l.date) + '</td><td>' + esc(l.label) +
            '</td><td>' + esc(l.away) + '</td></tr>';
        }).join('');
        document.getElementById('logs-empty').style.display = d.logs.length ? 'none' : '';
        openModal('m-logs');
      }).catch(function (er) { toast(er.message, 'err'); });
    } else if (act === 'msg') {
      pending = { kind: 'msg', id: id };
      document.getElementById('msg-title').textContent = 'Nhắn cho ' + s.name;
      document.getElementById('msg-text').value = '';
      openModal('m-msg'); document.getElementById('msg-text').focus();
    } else if (act === 'time') {
      pending = { kind: 'time', id: id };
      document.getElementById('time-title').textContent = 'Cộng thời gian cho ' + s.name;
      openModal('m-time');
    } else if (act === 'force') {
      confirmDo('Cưỡng chế thu bài', 'Thu bài của ' + s.name + ' (' + s.code + ') ngay bây giờ? Bài làm hiện có sẽ được chấm điểm.',
        function () { post('/api/teacher/submission/' + id + '/force_submit', {}, 'Đã thu bài.'); });
    } else if (act === 'release') {
      confirmDo('Mở khóa thiết bị', 'Cho phép ' + s.name + ' (' + s.code + ') đăng nhập lại bằng mã số này (kể cả trên thiết bị khác)? Thiết bị đang dùng sẽ bị thoát ra.',
        function () { post('/api/teacher/submission/' + id + '/release', {}, 'Đã mở khóa. Thí sinh hãy nhập lại mã số để tiếp tục.'); });
    }
  });

  document.getElementById('btn-broadcast').addEventListener('click', function () {
    pending = { kind: 'msg', id: 'all' };
    document.getElementById('msg-title').textContent = 'Nhắn cả phòng thi';
    document.getElementById('msg-text').value = '';
    openModal('m-msg'); document.getElementById('msg-text').focus();
  });
  document.getElementById('btn-addall').addEventListener('click', function () {
    pending = { kind: 'time', id: 'all' };
    document.getElementById('time-title').textContent = 'Cộng thời gian cho cả phòng';
    openModal('m-time');
  });

  document.getElementById('msg-send').addEventListener('click', function () {
    if (!pending || pending.kind !== 'msg') { return; }
    var text = document.getElementById('msg-text').value.trim();
    if (!text) { toast('Hãy nhập nội dung.', 'err'); return; }
    var url = pending.id === 'all' ? '/api/teacher/session/' + SID + '/broadcast' : '/api/teacher/submission/' + pending.id + '/message';
    closeModal('m-msg');
    post(url, { text: text }, 'Đã gửi thông điệp.');
  });
  document.getElementById('time-go').addEventListener('click', function () {
    if (!pending || pending.kind !== 'time') { return; }
    var minutes = parseInt(document.getElementById('time-min').value, 10);
    if (!minutes || minutes < 1) { toast('Số phút không hợp lệ.', 'err'); return; }
    var url = pending.id === 'all' ? '/api/teacher/session/' + SID + '/add_time_all' : '/api/teacher/submission/' + pending.id + '/add_time';
    closeModal('m-time');
    post(url, { minutes: minutes }, 'Đã cộng thêm ' + minutes + ' phút.');
  });

  document.getElementById('btn-close').addEventListener('click', function () {
    confirmDo('Đóng phòng thi', 'Đóng phòng và thu bài của tất cả thí sinh đang làm bài? Thao tác không thể hoàn tác.',
      function () { post('/api/teacher/session/' + SID + '/close', {}, 'Đã đóng phòng thi.').then(fetchState); });
  });

  /* ---------- mã QR, sao chép đường link ---------- */
  var qrFull = document.getElementById('qr-full');
  document.getElementById('qr-box').addEventListener('click', function () { qrFull.classList.add('show'); });
  document.getElementById('qr-close').addEventListener('click', function () { qrFull.classList.remove('show'); });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') { qrFull.classList.remove('show'); } });

  var ipSel = document.getElementById('ip-select');
  if (ipSel) {
    ipSel.addEventListener('change', function () {
      var ip = ipSel.value, u = boot.urls[ip];
      document.getElementById('room-url').value = u;
      document.getElementById('qr-url').textContent = u;
      var src = '/teacher/session/' + SID + '/qr.png?host=' + encodeURIComponent(ip) + '&t=' + Date.now();
      document.getElementById('qr-img').src = src;
      document.getElementById('qr-big').src = src;
    });
  }
  document.getElementById('btn-copy').addEventListener('click', function () {
    var input = document.getElementById('room-url');
    function done() { toast('Đã sao chép đường link.', 'ok'); }
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(input.value).then(done, function () { input.select(); document.execCommand('copy'); done(); });
    } else { input.select(); document.execCommand('copy'); done(); }
  });
  document.addEventListener('click', function once() {
    if (!soundOn) { enableSound(); }
    document.removeEventListener('click', once);
  });
})();
