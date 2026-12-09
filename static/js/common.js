/* Tiện ích dùng chung cho mọi trang */
(function () {
  'use strict';
  window.$ = function (s, r) { return (r || document).querySelector(s); };
  window.$$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  window.esc = function (s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  };
  window.csrf = function () {
    var m = document.querySelector('meta[name=csrf]');
    return m ? m.content : '';
  };

  /* Gọi API JSON/FormData. Ném lỗi (Error) nếu máy chủ trả ok=false hoặc lỗi HTTP. */
  window.api = function (url, opts) {
    opts = opts || {};
    var headers = { 'X-CSRF-Token': csrf() };
    var init = { method: opts.method || 'POST', headers: headers, credentials: 'same-origin' };
    if (opts.form) {
      init.body = opts.form;
    } else if (opts.body !== undefined) {
      headers['Content-Type'] = 'application/json';
      init.body = JSON.stringify(opts.body);
    }
    if (init.method === 'GET') { delete init.body; }
    return fetch(url, init).then(function (res) {
      return res.text().then(function (txt) {
        var data = null;
        try { data = JSON.parse(txt); } catch (e) { data = null; }
        if (!data) { var err = new Error('Máy chủ trả về dữ liệu không hợp lệ (HTTP ' + res.status + ').'); err.status = res.status; throw err; }
        if (res.status === 401 && data.code === 'login') {
          window.location.href = '/login?next=' + encodeURIComponent(location.pathname);
          throw new Error(data.error || 'Phiên đăng nhập đã hết hạn.');
        }
        if (!res.ok || data.ok === false) {
          var e2 = new Error(data.error || ('Lỗi HTTP ' + res.status));
          e2.status = res.status; e2.data = data;
          throw e2;
        }
        return data;
      });
    });
  };

  window.toast = function (msg, kind) {
    var box = document.getElementById('toasts');
    if (!box) { return; }
    var el = document.createElement('div');
    el.className = 'toast' + (kind ? ' ' + kind : '');
    el.textContent = msg;
    box.appendChild(el);
    setTimeout(function () { if (el.parentNode) { el.parentNode.removeChild(el); } }, kind === 'err' ? 6500 : 3500);
  };

  window.openModal = function (id) { var m = document.getElementById(id); if (m) { m.classList.add('show'); } };
  window.closeModal = function (id) { var m = document.getElementById(id); if (m) { m.classList.remove('show'); } };

  document.addEventListener('click', function (e) {
    var t = e.target;
    if (t && t.closest) {
      var c = t.closest('[data-close]');
      if (c) { var m = c.closest('.modal'); if (m) { m.classList.remove('show'); } }
    }
  });

  window.pad2 = function (n) { return (n < 10 ? '0' : '') + n; };
  window.fmtSecs = function (s) {
    s = Math.max(0, Math.floor(s));
    var h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), sec = s % 60;
    return (h > 0 ? h + ':' + pad2(m) : pad2(m)) + ':' + pad2(sec);
  };
  window.fmtClock = function (ts) {
    var d = new Date(ts * 1000);
    return pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
  };
})();
