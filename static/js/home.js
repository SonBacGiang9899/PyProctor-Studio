(function () {
  'use strict';
  var input = document.getElementById('room');
  var btn = document.getElementById('go');
  function go() {
    var v = (input.value || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
    if (!v) { input.focus(); return; }
    location.href = '/r/' + encodeURIComponent(v);
  }
  btn.addEventListener('click', go);
  input.addEventListener('keydown', function (e) { if (e.key === 'Enter') { go(); } });
})();
