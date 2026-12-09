/* Trang soạn đề: thông tin đề, thêm/sửa/xóa/sắp xếp câu hỏi, ảnh, nhập Excel */
(function () {
  'use strict';
  var boot = JSON.parse(document.getElementById('boot').textContent);
  var EXAM_ID = boot.exam_id;
  var QMAP = {};
  boot.questions.forEach(function (q) { QMAP[q.question_id] = q; });
  var LETTERS = 'ABCDEF';

  /* ---------- thông tin đề ---------- */
  document.getElementById('e-save').addEventListener('click', function () {
    api('/api/teacher/exam/save', { body: {
      exam_id: EXAM_ID,
      title: document.getElementById('e-title').value,
      subject: document.getElementById('e-subject').value,
      grade_class: document.getElementById('e-class').value,
      description: document.getElementById('e-desc').value
    } }).then(function () { toast('Đã lưu thông tin đề thi.', 'ok'); })
      .catch(function (e) { toast(e.message, 'err'); });
  });

  document.getElementById('btn-clone').addEventListener('click', function () {
    var b = this; b.disabled = true;
    api('/api/teacher/exam/' + EXAM_ID + '/clone').then(function (d) { location.href = '/teacher/exam/' + d.exam_id; })
      .catch(function (e) { b.disabled = false; toast(e.message, 'err'); });
  });

  /* ---------- nhập Excel / CSV (nối vào đề hiện tại) ---------- */
  var btnImport = document.getElementById('btn-import');
  if (btnImport) {
    btnImport.addEventListener('click', function () {
      document.getElementById('i-error').classList.add('hidden'); openModal('m-import');
    });
    document.getElementById('i-go').addEventListener('click', function () {
      var f = document.getElementById('i-file').files[0];
      var box = document.getElementById('i-error');
      box.classList.add('hidden');
      if (!f) { toast('Hãy chọn tệp Excel hoặc CSV.', 'err'); return; }
      var fd = new FormData();
      fd.append('file', f); fd.append('exam_id', EXAM_ID);
      var btn = this; btn.disabled = true;
      api('/api/teacher/import', { form: fd }).then(function (d) {
        toast('Đã nhập ' + d.count + ' câu hỏi.', 'ok'); location.reload();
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

  /* ---------- form câu hỏi ---------- */
  if (boot.locked) { return; }
  var editingId = null;
  var optState = [];           // câu 1 đáp án: [{text, correct}]
  var grpState = [];           // câu Điền Đúng/Sai: [{text, correct: 1 | 0 | null}]
  var typeSel = document.getElementById('q-type');
  var optsBox = document.getElementById('q-opts');
  var grpBox = document.getElementById('g-opts');

  function blankOpts() { var a = []; for (var i = 0; i < 4; i++) { a.push({ text: '', correct: false }); } return a; }
  function blankGrp() { var a = []; for (var i = 0; i < 4; i++) { a.push({ text: '', correct: null }); } return a; }

  function readOpts() {
    var rows = $$('.opt-row', optsBox);
    if (!rows.length) { return; }
    optState = rows.map(function (r) {
      return { text: $('input[type=text]', r).value, correct: $('input[type=radio]', r).checked };
    });
  }
  function readGrp() {
    var rows = $$('.g-row', grpBox);
    if (!rows.length) { return; }
    grpState = rows.map(function (r) {
      var c = r.querySelector('input[type=radio]:checked');
      return { text: $('input[type=text]', r).value, correct: c ? parseInt(c.value, 10) : null };
    });
  }

  function renderOpts() {
    optsBox.innerHTML = '';
    optState.forEach(function (o, i) {
      var row = document.createElement('div'); row.className = 'opt-row';
      var letter = document.createElement('span'); letter.className = 'letter'; letter.textContent = LETTERS[i];
      var chk = document.createElement('input'); chk.type = 'radio'; chk.name = 'copt'; chk.checked = !!o.correct;
      chk.title = 'Đánh dấu là đáp án đúng';
      var txt = document.createElement('input'); txt.type = 'text'; txt.maxLength = 500; txt.value = o.text;
      txt.placeholder = 'Nội dung phương án ' + LETTERS[i];
      var del = document.createElement('button'); del.type = 'button'; del.className = 'btn sm secondary';
      del.textContent = '✕'; del.title = 'Xóa phương án'; del.setAttribute('data-del-opt', i);
      if (optState.length <= 2) { del.disabled = true; }
      row.appendChild(letter); row.appendChild(chk); row.appendChild(txt); row.appendChild(del);
      optsBox.appendChild(row);
    });
    document.getElementById('q-add-opt').disabled = optState.length >= 6;
  }

  function renderGrp() {
    grpBox.innerHTML = '';
    grpState.forEach(function (o, i) {
      var row = document.createElement('div'); row.className = 'g-row';
      var letter = document.createElement('span'); letter.className = 'letter'; letter.textContent = 'abcdef'.charAt(i) + ')';
      var txt = document.createElement('input'); txt.type = 'text'; txt.maxLength = 500; txt.value = o.text;
      txt.placeholder = 'Nội dung ý ' + 'abcdef'.charAt(i) + ' (lời giải / nhận định cần xét Đúng hoặc Sai)';
      var tf = document.createElement('span'); tf.className = 'g-tf';
      [[1, 'Đúng'], [0, 'Sai']].forEach(function (pair) {
        var lab = document.createElement('label');
        var r = document.createElement('input'); r.type = 'radio'; r.name = 'g' + i; r.value = String(pair[0]);
        r.checked = (o.correct === pair[0]);
        lab.appendChild(r); lab.appendChild(document.createTextNode(' ' + pair[1]));
        tf.appendChild(lab);
      });
      var del = document.createElement('button'); del.type = 'button'; del.className = 'btn sm secondary';
      del.textContent = '✕'; del.title = 'Xóa ý'; del.setAttribute('data-del-grp', i);
      if (grpState.length <= 2) { del.disabled = true; }
      row.appendChild(letter); row.appendChild(txt); row.appendChild(tf); row.appendChild(del);
      grpBox.appendChild(row);
    });
    document.getElementById('g-add').disabled = grpState.length >= 6;
  }

  function showSections() {
    var t = typeSel.value;
    document.getElementById('sec-choice').classList.toggle('hidden', t !== 'single');
    document.getElementById('sec-group').classList.toggle('hidden', t !== 'tfgroup');
    document.getElementById('sec-short').classList.toggle('hidden', t !== 'short');
  }

  typeSel.addEventListener('change', showSections);

  optsBox.addEventListener('click', function (e) {
    var b = e.target.closest ? e.target.closest('[data-del-opt]') : null;
    if (!b) { return; }
    readOpts();
    optState.splice(parseInt(b.getAttribute('data-del-opt'), 10), 1);
    renderOpts();
  });
  grpBox.addEventListener('click', function (e) {
    var b = e.target.closest ? e.target.closest('[data-del-grp]') : null;
    if (!b) { return; }
    readGrp();
    grpState.splice(parseInt(b.getAttribute('data-del-grp'), 10), 1);
    renderGrp();
  });
  document.getElementById('q-add-opt').addEventListener('click', function () {
    readOpts();
    if (optState.length < 6) { optState.push({ text: '', correct: false }); }
    renderOpts();
  });
  document.getElementById('g-add').addEventListener('click', function () {
    readGrp();
    if (grpState.length < 6) { grpState.push({ text: '', correct: null }); }
    renderGrp();
  });

  function openForm(q) {
    if (q && q.q_type !== 'single' && q.q_type !== 'tfgroup' && q.q_type !== 'short') {
      toast('Câu hỏi này thuộc loại cũ không còn hỗ trợ sửa. Hãy xóa và tạo lại bằng loại mới.', 'err');
      return;
    }
    editingId = q ? q.question_id : null;
    document.getElementById('qm-title').textContent = q ? 'Sửa câu hỏi' : 'Thêm câu hỏi';
    document.getElementById('q-error').classList.add('hidden');
    document.getElementById('q-image').value = '';
    document.getElementById('q-img-remove').checked = false;
    var cur = document.getElementById('q-img-current');
    if (q && q.image) { document.getElementById('q-img-prev').src = q.image; cur.classList.remove('hidden'); }
    else { cur.classList.add('hidden'); }
    typeSel.value = q ? q.q_type : 'single';
    document.getElementById('q-content').value = q ? q.content : '';
    document.getElementById('q-points').value = q ? q.points : 1;
    document.getElementById('q-short').value = (q && q.q_type === 'short') ? q.correct.join('\n') : '';
    optState = blankOpts(); grpState = blankGrp();
    if (q && q.q_type === 'single') {
      optState = q.options.map(function (t, i) { return { text: t, correct: q.correct === i }; });
    } else if (q && q.q_type === 'tfgroup') {
      grpState = q.options.map(function (t, i) { return { text: t, correct: q.correct[i] }; });
    }
    renderOpts(); renderGrp(); showSections();
    openModal('qm');
    document.getElementById('q-content').focus();
  }

  document.getElementById('btn-addq').addEventListener('click', function () { openForm(null); });

  document.getElementById('q-save').addEventListener('click', function () {
    var errBox = document.getElementById('q-error');
    errBox.classList.add('hidden');
    var t = typeSel.value, options = [], correct = null;
    if (t === 'single') {
      readOpts();
      options = optState.map(function (o) { return o.text; });
      correct = [];
      optState.forEach(function (o, i) { if (o.correct) { correct.push(i); } });
    } else if (t === 'tfgroup') {
      readGrp();
      options = grpState.map(function (o) { return o.text; });
      correct = grpState.map(function (o) { return o.correct; });
    } else {
      correct = document.getElementById('q-short').value.split('\n');
    }
    var fd = new FormData();
    if (editingId) { fd.append('question_id', editingId); }
    fd.append('q_type', t);
    fd.append('content', document.getElementById('q-content').value);
    fd.append('points', document.getElementById('q-points').value);
    fd.append('options', JSON.stringify(options));
    fd.append('correct', JSON.stringify(correct));
    fd.append('remove_image', document.getElementById('q-img-remove').checked ? '1' : '0');
    var file = document.getElementById('q-image').files[0];
    if (file) { fd.append('image', file); }
    var btn = this; btn.disabled = true;
    api('/api/teacher/exam/' + EXAM_ID + '/question/save', { form: fd }).then(function () {
      location.reload();
    }).catch(function (e) {
      btn.disabled = false; errBox.textContent = e.message; errBox.classList.remove('hidden');
    });
  });

  /* ---------- thao tác trên danh sách ---------- */
  document.addEventListener('click', function (e) {
    var b = e.target.closest ? e.target.closest('.q-item [data-act]') : null;
    if (!b) { return; }
    var act = b.getAttribute('data-act'), id = parseInt(b.getAttribute('data-id'), 10);
    if (act === 'edit') { openForm(QMAP[id]); }
    else if (act === 'del') {
      if (!window.confirm('Xóa câu hỏi này?')) { return; }
      api('/api/teacher/question/' + id + '/delete').then(function () { location.reload(); })
        .catch(function (er) { toast(er.message, 'err'); });
    } else if (act === 'up' || act === 'down') {
      api('/api/teacher/question/' + id + '/move', { body: { dir: act } }).then(function () { location.reload(); })
        .catch(function (er) { toast(er.message, 'err'); });
    }
  });
})();
