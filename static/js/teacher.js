/* Trang quản lý đề thi (teacher_home) và trang cấu hình mở phòng (exam_open) */
(function () {
  'use strict';

  /* ---------- Trang kho đề ---------- */
  var btnNew = document.getElementById('btn-new');
  if (btnNew) {
    btnNew.addEventListener('click', function () { openModal('m-new'); document.getElementById('n-title').focus(); });
    document.getElementById('n-save').addEventListener('click', function () {
      var title = document.getElementById('n-title').value.trim();
      if (!title) { toast('Hãy nhập tên kỳ thi.', 'err'); return; }
      api('/api/teacher/exam/save', { body: {
        title: title, subject: document.getElementById('n-subject').value,
        grade_class: document.getElementById('n-class').value, description: document.getElementById('n-desc').value
      } }).then(function (d) { location.href = '/teacher/exam/' + d.exam_id; })
        .catch(function (e) { toast(e.message, 'err'); });
    });

    document.getElementById('btn-import').addEventListener('click', function () {
      document.getElementById('i-error').classList.add('hidden'); openModal('m-import');
    });
    document.getElementById('i-go').addEventListener('click', function () {
      var f = document.getElementById('i-file').files[0];
      var box = document.getElementById('i-error');
      box.classList.add('hidden');
      if (!f) { toast('Hãy chọn tệp Excel hoặc CSV.', 'err'); return; }
      var fd = new FormData();
      fd.append('file', f);
      fd.append('title', document.getElementById('i-title').value);
      fd.append('subject', document.getElementById('i-subject').value);
      var btn = this; btn.disabled = true;
      api('/api/teacher/import', { form: fd }).then(function (d) {
        toast('Đã nhập ' + d.count + ' câu hỏi.', 'ok');
        location.href = '/teacher/exam/' + d.exam_id;
      }).catch(function (e) {
        btn.disabled = false;
        var html = '<b>' + esc(e.message) + '</b>';
        if (e.data && e.data.errors) {
          html += '<ul>' + e.data.errors.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>';
        }
        box.innerHTML = html; box.classList.remove('hidden');
      });
    });
  }

  document.addEventListener('click', function (e) {
    var b = e.target.closest ? e.target.closest('[data-act]') : null;
    if (!b) { return; }
    var act = b.getAttribute('data-act'), id = b.getAttribute('data-id');
    if (act === 'clone') {
      b.disabled = true;
      api('/api/teacher/exam/' + id + '/clone').then(function (d) { location.href = '/teacher/exam/' + d.exam_id; })
        .catch(function (er) { b.disabled = false; toast(er.message, 'err'); });
    } else if (act === 'delete-exam') {
      if (!window.confirm('Xóa đề «' + b.getAttribute('data-title') + '» cùng toàn bộ câu hỏi và kết quả các phòng thi của đề này?\nThao tác không thể hoàn tác.')) { return; }
      api('/api/teacher/exam/' + id + '/delete').then(function () { location.reload(); })
        .catch(function (er) { toast(er.message, 'err'); });
    } else if (act === 'delete-session') {
      if (!window.confirm('Xóa phòng thi này cùng toàn bộ bài làm và nhật ký vi phạm? Hãy xuất Excel trước nếu cần lưu.')) { return; }
      api('/api/teacher/session/' + id + '/delete').then(function () { location.reload(); })
        .catch(function (er) { toast(er.message, 'err'); });
    }
  });

  /* ---------- Trang cấu hình mở phòng ---------- */
  var openBtn = document.getElementById('o-submit');
  if (openBtn) {
    $$('[data-min]').forEach(function (b) {
      b.addEventListener('click', function () { document.getElementById('o-duration').value = b.getAttribute('data-min'); });
    });
    openBtn.addEventListener('click', function () {
      var err = document.getElementById('o-error');
      err.classList.add('hidden');
      var enforce = document.querySelector('input[name=enforce]:checked');
      var body = {
        duration_mins: document.getElementById('o-duration').value,
        schedule: document.getElementById('o-schedule').value,
        entry_window_mins: document.getElementById('o-entry').value,
        shuffle: document.getElementById('o-shuffle').checked,
        max_violations: document.getElementById('o-max').value,
        enforce_mode: enforce ? enforce.value : 'flag',
        show_result: document.getElementById('o-show').value,
        score_scale: document.getElementById('o-scale').value
      };
      openBtn.disabled = true;
      api('/api/teacher/exam/' + document.getElementById('exam-id').value + '/session', { body: body })
        .then(function (d) { location.href = d.url; })
        .catch(function (e) { openBtn.disabled = false; err.textContent = e.message; err.classList.remove('hidden'); });
    });
  }
})();
