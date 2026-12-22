(() => {
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => [...document.querySelectorAll(s)];
  const ic = window.ic;
  const store = {
    get(k) { try { return localStorage.getItem(k) || ''; } catch { return ''; } },
    set(k, v) { try { localStorage.setItem(k, v); } catch { /* bỏ qua */ } },
  };
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = (v) => (Math.round(v * 100) / 100).toLocaleString('vi-VN');
  const isExcel = (ex) => ex && ex.type === 'excel';
  const typeOf = (ex) => (ex && ex.type) || 'word';
  // bài chấm theo kịch bản (AutoCAD, Python…): đuôi file lấy từ máy chủ (ex.accept)
  const extOf = (ex) => (ex && ex.accept && ex.accept.length ? ex.accept.join(', ')
    : ({ word: '.docx', excel: '.xlsx', ppt: '.pptx', quiz: '' }[typeOf(ex)] || ''));
  const extOk = (ex, name) => extOf(ex).split(', ').some((e) => e && name.toLowerCase().endsWith(e));
  const isQuiz = (ex) => ex && ex.type === 'quiz';
  const tone = (r) => (r >= 0.8 ? 'ok' : r >= 0.5 ? 'mid' : 'low');

  let user = null;
  let exercises = [];
  let sets = [];          // các bộ bài giáo viên đang mở: { key, type, kind, label }
  let options = {};       // tùy chọn giáo viên đặt, vd { excel_download: true }
  let current = null;
  let curSet = '';
  let pollTimer = null;
  let qToken = 0;

  async function api(url, opts) {
    const r = await fetch(url, opts);
    if (r.status === 401 && url !== '/api/login') { showLogin(); throw new Error('Chưa đăng nhập'); }
    const d = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(d.error || `Lỗi ${r.status}`);
    return d;
  }
  const post = (url, body) => api(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });

  // ---------------- Biểu tượng tĩnh ----------------
  $('#btn-pw').innerHTML = ic('key');
  $('#btn-logout').innerHTML = ic('logout');
  $('#btn-lessons').innerHTML = `${ic('book')}<span class="lbl">Xem bài học</span>`;
  $('#btn-stream').innerHTML = `${ic('monitor')}<span class="lbl">Màn hình GV</span><span class="dot"></span>`;

  // Chấm xanh trên nút "Màn hình GV" khi giáo viên đang chiếu
  async function refreshStream() {
    try {
      const r = await (await fetch('/api/stream/status')).json();
      $('#btn-stream .dot').className = `dot${r.live ? ' on' : ''}`;
      $('#btn-stream').classList.toggle('live', !!r.live);
    } catch { /* bỏ qua */ }
  }
  refreshStream();
  setInterval(() => { if (!document.hidden) refreshStream(); }, 10000);
  $('#drop-icon').innerHTML = ic('upload');
  document.querySelectorAll('[data-close]').forEach((b) => { b.innerHTML = ic('x'); b.onclick = () => b.closest('dialog').close(); });

  // ---------------- Đăng nhập ----------------
  function showLogin() {
    clearTimeout(pollTimer);
    $('#app-view').hidden = true;
    $('#login-view').hidden = false;
    $('#lg-user').focus();
  }

  async function showApp(u) {
    user = u;
    $('#login-view').hidden = true;
    $('#app-view').hidden = false;
    $('#u-name').textContent = u.full_name;
    $('#u-sub').textContent = [u.username, u.class_name].filter(Boolean).join(' · ');
    $('#u-avatar').textContent = (u.full_name.trim().split(/\s+/).pop() || '?')[0].toUpperCase();
    await loadExercises();
    // Giáo viên có thể mở/đóng phần bài bất cứ lúc nào -> cập nhật thanh trên định kỳ
    clearInterval(showApp.timer);
    showApp.timer = setInterval(() => { if (!document.hidden) loadExercises(true).catch(() => {}); }, 30000);
  }

  $('#login-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    $('#lg-msg').textContent = '';
    try {
      const d = await post('/api/login', { username: $('#lg-user').value.trim(), password: $('#lg-pass').value });
      $('#lg-pass').value = '';
      showApp(d.user);
    } catch (err) { $('#lg-msg').textContent = err.message; }
  });

  $('#btn-logout').onclick = async () => { await post('/api/logout', {}); location.reload(); };

  $('#btn-pw').onclick = () => { $('#pw-msg').textContent = ''; $('#pw-form').reset(); $('#dlg-pw').showModal(); };
  $('#pw-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const m = $('#pw-msg');
    try {
      await post('/api/me/password', { old_password: $('#pw-old').value, new_password: $('#pw-new').value });
      m.className = 'msg ok-text';
      m.textContent = 'Đã đổi mật khẩu';
      setTimeout(() => $('#dlg-pw').close(), 800);
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; }
  });

  // ---------------- Chọn bộ bài / bài ----------------
  // Thanh trên chỉ có liên kết các bộ bài giáo viên cho phép (Thực hành / Kiểm tra / Thi KTHP của Word, Excel, PowerPoint)
  const KIND_NAME = { th: 'Thực hành', kt: 'Kiểm tra', thi: 'Thi KTHP' };
  // nhãn ngắn theo phần mềm (nhiều loại bài cùng mở: Word, Excel, AutoCAD, Python…); kiểm tra / thi có tiền tố
  const TYPE_SHORT = { word: 'Word', excel: 'Excel', ppt: 'PowerPoint', quiz: 'Trắc nghiệm', cad: 'AutoCAD', python: 'Python' };
  const navName = (s) => (s.type === 'quiz' && s.kind === 'th' ? 'Ôn tập'
    : `${s.kind === 'kt' ? 'KT ' : s.kind === 'thi' ? 'Thi ' : ''}${TYPE_SHORT[s.type] || KIND_NAME[s.kind]}`);
  function renderNav() {
    $('#set-nav').innerHTML = sets.map((s) => `<a href="#" data-set="${s.key}" class="k-${s.kind}${s.key === curSet ? ' active' : ''}"
      title="${esc(s.label)}">${ic(s.type)}<span>${esc(navName(s))}</span>${s.kind === 'th' ? ''
  : `<span class="kind ${s.kind}">${s.kind === 'kt' ? 'KT' : 'THI'}</span>`}</a>`).join('');
  }
  $('#set-nav').addEventListener('click', (e) => {
    const a = e.target.closest('a[data-set]');
    if (!a) return;
    e.preventDefault();
    if (a.dataset.set !== curSet) setSet(a.dataset.set);
  });

  async function loadExercises(keep) {
    const d = await api('/api/exercises');
    exercises = d.exercises;
    sets = d.sets;
    options = d.options || {};
    // Có lộ trình môn học: nút "Lộ trình học" (học liệu theo chương) thay cho "Xem bài học"
    if (options.course) {
      $('#btn-lessons').href = '/hoc-lieu.html';
      $('#btn-lessons').removeAttribute('target');
      $('#btn-lessons').innerHTML = `${ic('route')}<span class="lbl">Lộ trình học</span>`;
      $('#btn-lessons').title = 'Học liệu theo chương: bài giảng, phiếu thực hành, tệp mẫu, bài chấm';
    }
    $('#btn-lessons').hidden = !options.lessons_open && !options.course;
    const none = !sets.length;
    $('#no-access').hidden = !none;
    $('.work').hidden = none;
    $('.picker').hidden = none;
    if (none) {
      current = null;
      curSet = '';
      renderNav();
      return;
    }
    // giữ bài đang làm nếu vẫn còn được phép
    if (keep && current && exercises.some((e) => e.id === current.id)) {
      current = exercises.find((e) => e.id === current.id);
      renderNav();
      return renderChips();
    }
    const fromHash = decodeURIComponent(location.hash.slice(1)).toUpperCase();
    const want = exercises.find((e) => e.id === fromHash) || exercises.find((e) => e.id === store.get('exercise'))
      || exercises.find((e) => e.set === store.get('set')) || exercises[0];
    setSet(want ? want.set : sets[0].key, want && want.id);
  }

  function renderChips() {
    const list = exercises.filter((e) => e.set === curSet);
    $('#chips').innerHTML = list.map((e) => {
      const b = e.best;
      const gr = b ? window.gradeOf(b.score, b.max) : null;
      const badge = gr ? `<span class="score ${gr.cls}" title="Điểm cao nhất: ${gr.letter}">${gr.letter}</span>` : '';
      return `<button type="button" class="chip-btn${e.id === (current && current.id) ? ' active' : ''}${e.ready ? '' : ' locked'}"
        data-id="${e.id}" title="${esc(e.title || e.id)}">${e.id}${badge}</button>`;
    }).join('');
  }

  function setSet(key, pick) {
    curSet = key;
    store.set('set', key);
    renderNav();
    const list = exercises.filter((e) => e.set === key);
    current = list.find((e) => e.id === pick) || list[0] || null;
    renderChips();
    if (current) select(current.id);
    else {
      const st = sets.find((x) => x.key === key);
      const exam = st && st.kind !== 'th';
      $('#q-title').textContent = exam ? `${st.label} · chưa được phát đề` : 'Phần này chưa có bài';
      $('#q-badge').hidden = true;
      $('#q-actions').innerHTML = '';
      $('#q-dl').innerHTML = '';
      $('#q-body').innerHTML = exam ? `<div class="status">${ic('clock')}<span>Giáo viên chưa phát đề phần này cho bạn.
        Khi được phát đề, bài của bạn sẽ tự hiện ở đây (trang tự cập nhật trong vòng 30 giây).</span></div>` : '';
      $('#result-card').hidden = true;
      $('#hist-card').hidden = true;
      showFile();
    }
  }
  $('#chips').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-id]');
    if (b) select(b.dataset.id);
  });

  function select(id) {
    const prev = current;
    current = exercises.find((e) => e.id === id);
    store.set('exercise', id);
    history.replaceState(null, '', `#${id}`);
    renderChips();
    $('#q-title').textContent = `${current.id}${current.title ? ' · ' + current.title : ''}`;
    $('#q-badge').hidden = current.ready;
    if (prev && prev.id !== id) { fileInput.value = ''; }
    fileInput.accept = extOf(current);
    $('#submit-card').hidden = isQuiz(current);
    showFile();
    $('#form-msg').textContent = '';
    showQuestion(current);
    loadHistory(true);
  }

  // ---------------- Đề bài ----------------
  // Web chạy HTTP qua địa chỉ LAN: Chrome/Edge có thể chặn file tải về ("Insecure download blocked").
  // Khi SV bấm tải, nhắc cách giữ lại file.
  const insecureLan = location.protocol === 'http:' && !['localhost', '127.0.0.1', '[::1]'].includes(location.hostname);
  $('#q-card .q-head').addEventListener('click', (e) => {
    if (!insecureLan || !e.target.closest('a[href]') || $('#dl-hint')) return;
    $('#q-body').insertAdjacentHTML('afterbegin', `<div class="status" id="dl-hint" style="margin-bottom:12px">
      ${ic('download')}<span>Nếu trình duyệt báo <b>“Insecure download blocked”</b> (Đã chặn tải xuống không an toàn):
      bấm biểu tượng tải xuống trên thanh công cụ, chọn <b>Keep / Giữ lại</b> để lưu file.</span></div>`);
  });

  async function showQuestion(ex) {
    const my = ++qToken;
    const body = $('#q-body');
    const actions = $('#q-actions');
    actions.innerHTML = '';
    $('#q-dl').innerHTML = '';
    body.innerHTML = '<div class="status"><span class="spinner"></span>Đang tải đề…</div>';
    stopQuizTimers();
    if (isQuiz(ex)) return showQuiz(ex, my);
    attachLinks(ex);
    if (ex.plugin) return showPlugin(ex);
    if (isExcel(ex)) return showExcel(ex, my);
    if (typeOf(ex) === 'ppt') return showPpt(ex, my);
    let pages = null;
    if (ex.has_key) {
      try { pages = (await api(`/api/exercises/${ex.id}/pages`)).pages; } catch { /* dùng ảnh dự phòng */ }
    }
    if (my !== qToken) return;
    if (!pages && ex.image) pages = [ex.image];
    if (ex.requirements && ex.requirements.length) {
      actions.innerHTML = `<button type="button" class="btn sm ghost" id="btn-req" title="Xem các yêu cầu chấm điểm">${ic('list')} Yêu cầu chi tiết</button>`;
      $('#btn-req').onclick = () => showRequirements(ex);
    }
    body.innerHTML = pages
      ? `<div class="q-pages" id="q-pages">${pages.map((u, i) => `<img src="${esc(u)}" alt="Trang ${i + 1}" draggable="false">`).join('')}</div>`
      : '<p class="muted">Chưa có đề.</p>';
    const qp = $('#q-pages');
    if (qp) {   // chặn chuột phải / kéo ảnh đề
      qp.addEventListener('contextmenu', (e) => e.preventDefault());
      qp.addEventListener('dragstart', (e) => e.preventDefault());
    }
  }

  // ---------------- Bài chấm theo kịch bản (AutoCAD, Python, Word/Excel của môn) ----------------
  function showPlugin(ex) {
    if (ex.sheet_url) {
      $('#q-actions').innerHTML = `<a class="btn sm" href="${esc(ex.sheet_url)}" target="_blank" rel="noopener">${ic('file')} Mở phiếu bài</a>`;
    }
    const reqs = ex.requirements || [];
    const cad = (ex.accept || []).includes('.dwg');
    const py = (ex.accept || []).includes('.py');
    $('#q-body').innerHTML = (ex.error ? `<div class="status error">${esc(ex.error)}</div>` : '')
      + (ex.description ? `<div class="plugin-desc">${esc(ex.description).replace(/\n/g, '<br>')}</div>` : '')
      + (reqs.length ? `<div class="sec-title">Máy chấm · ${num(ex.max_score)} điểm</div><ol class="req-list">${reqs.map((r) =>
        `<li><span>${esc(r.description)}</span><b>${num(r.points)}</b></li>`).join('')}</ol>`
        : ex.max_score ? `<div class="sec-title">Máy chấm · ${num(ex.max_score)} điểm (chỉ báo điểm, không hiện chi tiết)</div>` : '')
      + (ex.gv && ex.gv.length ? `<div class="sec-title">Giáo viên chấm thêm · ${num(ex.gv_points)} điểm</div><ol class="req-list gv">${ex.gv.map((r) =>
        `<li><span>${esc(r.description)}</span><b>${num(r.points)}</b></li>`).join('')}</ol>` : '')
      + `<p class="muted plugin-tip">${ic('upload')} Nộp file <b>${esc(extOf(ex))}</b>${cad ? ' – nộp .dwg (AutoCAD 2013 trở lên) hoặc bản .dxf lưu bằng Save As' : ''}${py
        ? ' – bài được chạy với các bộ kiểm thử; đừng để lệnh input() ở cấp tệp' : ''}. Nộp lại nhiều lần được, máy giữ điểm cao nhất.</p>`;
  }

  // Cửa sổ "Yêu cầu chi tiết" của bài Word
  function showRequirements(ex) {
    $('#req-title').textContent = `Yêu cầu chi tiết · ${ex.id} · ${num(ex.max_score)} điểm`;
    $('#req-body').innerHTML = `<ol class="req-list">${ex.requirements.map((r) =>
      `<li><span>${esc(r.description)}</span><b>${num(r.points)}</b></li>`).join('')}</ol>`;
    $('#dlg-req').showModal();
  }

  // ---------------- Đề PowerPoint: ảnh các slide mẫu ----------------
  async function showPpt(ex, my) {
    let d;
    try { d = await api(`/api/exercises/${ex.id}/ppt`); } catch (err) {
      if (my === qToken) $('#q-body').innerHTML = `<div class="status error">${esc(err.message)}</div>`;
      return;
    }
    if (my !== qToken) return;
    if (d.media) {
      $('#q-actions').innerHTML = `<a class="btn green sm" href="/api/exercises/${ex.id}/media" title="${d.media_count} hình ảnh dùng trong bài">${ic('image')} Tải ảnh</a>`;
    }
    // tiêu chí bắt buộc (áp cho mọi bài PowerPoint) lên đầu, có nhãn
    const reqs = [...d.requirements.filter((r) => r.hard), ...d.requirements.filter((r) => !r.hard)];
    const hard = reqs.filter((r) => r.hard);
    $('#q-body').innerHTML = `<div class="q-pages slides" id="q-pages">${d.slides.map((u, i) =>
      `<figure><img src="${esc(u)}" alt="Slide ${i + 1}" draggable="false"><figcaption>Slide ${i + 1}</figcaption></figure>`).join('')}</div>`
      + (hard.length ? `<div class="hard-note">${ic('alert')}<div><b>Yêu cầu bắt buộc (mọi bài PowerPoint)</b>
          <ol>${hard.map((r) => `<li>${esc(r.description)}</li>`).join('')}</ol></div></div>` : '')
      + (reqs.length ? `<div class="sec-title">Yêu cầu · ${num(d.max_score)} điểm</div><ol class="req-list">${reqs.map((r) =>
        `<li><span>${esc(r.description)}${r.hard ? ' <em class="hard-tag">Bắt buộc</em>' : ''}</span><b>${num(r.points)}</b></li>`).join('')}</ol>` : '');
    const qp = $('#q-pages');
    qp.addEventListener('contextmenu', (e) => e.preventDefault());
    qp.addEventListener('dragstart', (e) => e.preventDefault());
  }

  const colName = (c) => { let s = ''; for (; c; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };

  function tableHtml(t) {
    let h = `<table class="xl"><colgroup><col class="xl-rh">${t.cols.map((w) => `<col style="width:${w}px">`).join('')}</colgroup>`
      + `<thead><tr><th></th>${t.cols.map((w, i) => `<th${w ? '' : ' hidden'}>${colName(i + 1)}</th>`).join('')}</tr></thead><tbody>`;
    t.rows.forEach((row, r) => {
      if (!row.h) return;
      h += `<tr style="height:${row.h}px"><th>${r + 1}</th>`;
      row.cells.forEach((c, ci) => {
        if (c === null) return;
        if (!t.cols[ci]) { h += '<td hidden></td>'; return; }
        const st = [];
        if (c.b) st.push('font-weight:700');
        if (c.i) st.push('font-style:italic');
        if (c.u) st.push('text-decoration:underline');
        if (c.c) st.push(`color:${c.c}`);
        if (c.bg) st.push(`background:${c.bg}`);
        if (c.fs) st.push(`font-size:${Math.round(c.fs * 96 / 72)}px`);
        if (c.a) st.push(`text-align:${c.a}`);
        if (c.w) st.push('white-space:pre-wrap');
        for (const [side, w] of Object.entries(c.bd || {})) st.push(`border-${side}:${w} solid #222`);
        h += `<td${c.cs ? ` colspan="${c.cs}"` : ''}${c.rs ? ` rowspan="${c.rs}"` : ''}${st.length ? ` style="${st.join(';')}"` : ''}>${esc(c.t)}</td>`;
      });
      h += '</tr>';
    });
    return `${h}</tbody></table>`;
  }

  async function showExcel(ex, my) {
    let d;
    try { d = await api(`/api/exercises/${ex.id}/excel`); } catch (err) {
      if (my === qToken) $('#q-body').innerHTML = `<div class="status error">${esc(err.message)}</div>`;
      return;
    }
    if (my !== qToken) return;
    if (options.excel_download) {
      $('#q-dl').innerHTML += `<a class="btn green sm" href="/api/exercises/${ex.id}/download" download="${ex.id}.xlsx"
        title="Tải file đề ${ex.id}.xlsx – nếu trình duyệt báo chặn tải xuống: mở danh sách tải xuống, bấm “Giữ lại” (Keep)">${ic('download')} Tải đề</a>`;
    }
    $('#q-body').innerHTML = `
      ${d.requirements.length ? `<div class="sec-title" style="margin-top:0">Yêu cầu</div>
        <div class="xl-req">${d.requirements.map((q) => `<p${q.b ? ' class="b"' : ''}>${esc(q.text)}</p>`).join('')}</div>` : ''}
      <div class="sec-title">Bảng tính · sheet ${esc(d.sheet)}</div>
      <div class="xl-wrap">${tableHtml(d.table)}</div>`;
  }

  // ---------------- Tệp kèm đề (vd. văn bản thô cần định dạng) ----------------
  function attachLinks(ex) {
    $('#q-dl').innerHTML = (ex.files || []).map((f) => `<a class="btn green sm" href="/api/exercises/${ex.id}/files/${encodeURIComponent(f.name)}"
      download="${esc(f.name)}" title="Tải tệp kèm đề · ${Math.max(1, Math.round(f.size / 1024))} KB">${ic('download')} ${esc(f.name)}</a>`).join(' ');
  }

  // ---------------- Trắc nghiệm ----------------
  // Máy chủ giữ đáp án, thứ tự câu và giờ kết thúc; trang chỉ hiển thị, lưu dần câu trả lời và nộp.
  let run = null;   // { ex, token, deadline, skew, answers, n, tick, saveT, dirty }
  function stopQuizTimers() {
    if (!run) return;
    clearInterval(run.tick);
    clearTimeout(run.saveT);
    if (run.dirty) saveQuiz(true);
    run = null;
  }
  window.addEventListener('beforeunload', () => { if (run && run.dirty) saveQuiz(true); });

  const LET = 'ABCDEFGH';
  async function showQuiz(ex, my) {
    let st;
    try { st = await api(`/api/quiz/${ex.id}`); } catch (err) {
      if (my === qToken) $('#q-body').innerHTML = `<div class="status error">${esc(err.message)}</div>`;
      return;
    }
    if (my !== qToken) return;
    const exam = !ex.set.endsWith('-th');
    const facts = [`<b>${st.questions}</b> câu`, st.time_limit_min ? `<b>${st.time_limit_min}</b> phút` : 'Không giới hạn thời gian',
      `Thang điểm <b>${num(st.max_score)}</b>`,
      st.attempts ? `Làm tối đa <b>${st.attempts}</b> lần · đã làm <b>${st.used}</b>` : `Làm nhiều lần · đã làm <b>${st.used}</b>`,
      st.show_answers ? 'Xem đáp án sau khi nộp' : 'Chỉ báo điểm sau khi nộp'];
    $('#q-body').innerHTML = `<div class="quiz-intro">
      ${st.description ? `<p style="margin:0">${esc(st.description)}</p>` : ''}
      <ul class="quiz-facts">${facts.map((f) => `<li>${f}</li>`).join('')}</ul>
      ${exam ? `<div class="hard-note">${ic('alert')}<div><b>Bài ${st.attempts === 1 ? 'chỉ làm 1 lần' : 'kiểm tra'}</b>
        <ol><li>Bấm “Bắt đầu” là bắt đầu tính giờ; đóng trang giờ vẫn chạy.</li>
        <li>Câu trả lời được lưu tự động; hết giờ hệ thống tự nộp phần đã lưu.</li>
        <li>Mỗi học viên có thứ tự câu hỏi và phương án riêng.</li></ol></div></div>` : ''}
      <div>${st.can_start
    ? `<button class="btn primary" id="quiz-go">${ic('play')} ${st.in_progress ? 'Làm tiếp' : st.used ? 'Làm lại' : 'Bắt đầu làm bài'}</button>`
    : `<span class="pill off">${st.attempts === 1 ? 'Bạn đã làm bài này' : 'Đã hết số lần làm'}</span>`}</div></div>`;
    const go = $('#quiz-go');
    if (go) go.onclick = () => startQuiz(ex, st);
  }

  async function startQuiz(ex, st) {
    if (!st.in_progress && st.time_limit_min && !confirm(`Bắt đầu tính ${st.time_limit_min} phút cho bài ${ex.id}?`)) return;
    let d;
    try { d = await api(`/api/quiz/${ex.id}/start`, { method: 'POST' }); } catch (err) { alert(err.message); return; }
    if (!current || current.id !== ex.id) return;
    run = { ex: ex.id, token: d.token, deadline: d.deadline, skew: d.now - Date.now(), answers: d.answers || {}, n: d.items.length };
    const body = $('#q-body');
    body.innerHTML = `<div class="quiz-bar"><span class="quiz-time" id="qz-time">${d.deadline ? '' : '∞'}</span>
        <span class="muted" id="qz-count"></span><div class="quiz-map" id="qz-map">${d.items.map((it) => `<a href="#qz-${it.n}" data-n="${it.n}">${it.n}</a>`).join('')}</div>
        <span class="quiz-save muted" id="qz-save"></span>
        <button class="btn primary" id="qz-submit">${ic('send')} Nộp bài</button></div>
      <div id="qz-list">${d.items.map((it) => `<div class="quiz-q" id="qz-${it.n}" data-n="${it.n}"><p><b>Câu ${it.n}.</b>${esc(it.q)}</p>
        ${it.options.map((o, k) => `<label class="quiz-opt"><input type="radio" name="qz${it.n}" value="${k}"${run.answers[it.n] === k ? ' checked' : ''}>
          <span class="l">${LET[k]}.</span><span>${esc(o)}</span></label>`).join('')}</div>`).join('')}</div>`;
    $('#qz-list').addEventListener('change', (e) => {
      const inp = e.target.closest('input[type=radio]');
      if (!inp || !run) return;
      run.answers[inp.name.slice(2)] = Number(inp.value);
      run.dirty = true;
      markQuiz();
      clearTimeout(run.saveT);
      run.saveT = setTimeout(() => saveQuiz(), 1200);
    });
    $('#qz-map').addEventListener('click', (e) => {
      const a = e.target.closest('a[data-n]');
      if (!a) return;
      e.preventDefault();
      document.getElementById(`qz-${a.dataset.n}`).scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
    $('#qz-submit').onclick = () => {
      const left = run.n - Object.keys(run.answers).length;
      if (!confirm(left ? `Còn ${left} câu chưa trả lời. Vẫn nộp bài?` : 'Nộp bài?')) return;
      submitQuiz(false);
    };
    markQuiz();
    if (run.deadline) { tickQuiz(); run.tick = setInterval(tickQuiz, 1000); }
  }

  function markQuiz() {
    const done = Object.keys(run.answers).length;
    $('#qz-count').textContent = `Đã trả lời ${done}/${run.n}`;
    $$('#qz-map a').forEach((a) => a.classList.toggle('on', run.answers[a.dataset.n] !== undefined));
    $$('#qz-list .quiz-q').forEach((q) => q.classList.toggle('on', run.answers[q.dataset.n] !== undefined));
  }

  function tickQuiz() {
    if (!run) return;
    const left = Math.max(0, Math.round((run.deadline - (Date.now() + run.skew)) / 1000));
    const el = $('#qz-time');
    el.textContent = `${String(Math.floor(left / 60)).padStart(2, '0')}:${String(left % 60).padStart(2, '0')}`;
    el.classList.toggle('warn', left <= 60);
    if (left <= 0) submitQuiz(true);
  }

  async function saveQuiz(beacon) {
    if (!run) return;
    const r = run;
    const url = `/api/quiz/${r.ex}/attempt/${r.token}`;
    const body = JSON.stringify({ answers: r.answers });
    r.dirty = false;
    if (beacon) {     // đóng trang / chuyển bài: gửi nốt, không chờ
      fetch(url, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body, keepalive: true }).catch(() => {});
      return;
    }
    try {
      await api(url, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body });
      if (run === r) $('#qz-save').textContent = `Đã lưu ${new Date().toLocaleTimeString('vi-VN').slice(0, 5)}`;
    } catch (err) {
      if (run === r) { r.dirty = true; $('#qz-save').textContent = 'Chưa lưu được – sẽ thử lại'; r.saveT = setTimeout(() => saveQuiz(), 4000); }
    }
  }

  async function submitQuiz(auto) {
    if (!run || run.sending) return;
    const r = run;
    r.sending = true;
    clearInterval(r.tick);
    clearTimeout(r.saveT);
    $('#qz-submit').disabled = true;
    try {
      const d = await post(`/api/quiz/${r.ex}/attempt/${r.token}/submit`, { answers: r.answers });
      run = null;
      if (auto) alert('Hết giờ – bài đã được nộp.');
      watch(d.token);
    } catch (err) {
      run = null;
      if (!/Bài đã nộp|hết giờ/i.test(err.message)) alert(err.message);
    }
    loadHistory();
    if (current && current.id === r.ex) showQuiz(current, ++qToken);
    loadExercises(true);
  }

  // ---------------- Nộp bài ----------------
  const fileInput = $('#f-file');
  const drop = $('#drop');

  function showFile() {
    const f = fileInput.files[0];
    drop.classList.toggle('has-file', !!f);
    $('#drop-text').innerHTML = f
      ? `<b>${esc(f.name)}</b> · ${(f.size / 1024).toFixed(0)} KB`
      : `Chọn hoặc kéo thả file <b>${current ? extOf(current) : ''}</b>`;
    $('#btn-submit').disabled = !(current && current.ready && f);
  }
  fileInput.addEventListener('change', showFile);
  ['dragenter', 'dragover'].forEach((t) => drop.addEventListener(t, () => drop.classList.add('over')));
  ['dragleave', 'drop'].forEach((t) => drop.addEventListener(t, () => drop.classList.remove('over')));

  $('#submit-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const f = fileInput.files[0];
    const m = $('#form-msg');
    m.textContent = '';
    if (!f) return;
    if (!extOk(current, f.name)) { m.textContent = `Cần file ${extOf(current)}`; return; }
    if (f.size > 10 * 1024 * 1024) { m.textContent = 'File quá 10MB'; return; }
    const fd = new FormData();
    fd.append('exercise', current.id);
    fd.append('file', f);
    $('#btn-submit').disabled = true;
    try {
      const d = await api('/api/submit', { method: 'POST', body: fd });
      fileInput.value = '';
      showFile();
      watch(d.token);
      loadHistory();
    } catch (err) { m.textContent = err.message; showFile(); }
  });

  // ---------------- Kết quả ----------------
  function watch(token) {
    clearTimeout(pollTimer);
    $('#result-card').hidden = false;
    poll(token);
  }

  async function poll(token) {
    let s;
    try { s = await api(`/api/submissions/${encodeURIComponent(token)}`); } catch {
      pollTimer = setTimeout(() => poll(token), 3000);
      return;
    }
    renderResult(s);
    if (s.status === 'queued' || s.status === 'grading') {
      pollTimer = setTimeout(() => poll(token), 1500);
    } else {
      loadHistory();
      loadExercises(true);   // cập nhật điểm trên nút bài
    }
  }

  function renderResult(s) {
    $('#r-meta').textContent = s.created_at ? s.created_at.slice(11, 16) + ' · ' + s.created_at.slice(8, 10) + '/' + s.created_at.slice(5, 7) : '';
    const body = $('#r-body');
    if (s.status === 'queued') {
      body.innerHTML = `<div class="status"><span class="spinner"></span>Đang xếp hàng${s.position ? ` · thứ ${s.position}` : ''}</div>`;
      return;
    }
    if (s.status === 'grading') {
      body.innerHTML = '<div class="status"><span class="spinner"></span>Đang chấm…</div>';
      return;
    }
    if (s.status === 'error') {
      body.innerHTML = `<div class="status error">${ic('alert')}${esc(s.error)}</div>`;
      return;
    }
    // Sinh viên xem điểm chữ (A–F, quy đổi từ thang 10); tiêu chí gói trong "Chi tiết"
    const gr = window.gradeOf(s.score, s.max_score);
    const ok = s.criteria.filter((c) => c.passed).length;
    const summary = s.quiz ? `${s.quiz.correct}/${s.quiz.total} câu đúng${s.quiz.blank ? ` · ${s.quiz.blank} câu bỏ trống` : ''}`
      : s.criteria.length ? `${ok}/${s.criteria.length} tiêu chí đạt` : `Điểm máy chấm: ${num(s.score)}/${num(s.max_score)}`;
    body.innerHTML = `<div class="score-ring"><div class="ring" style="--p:${Math.round(gr.v10 * 10)};--c:${gr.color}">
        <span class="grade-letter" style="color:${gr.color}">${gr.letter}</span></div>
      <div><div class="grade-line">Kết quả: <b class="grade-pill ${gr.cls}">Điểm ${gr.letter}</b></div>
        <div class="muted">${summary}</div>
        ${s.note ? `<div class="muted plugin-note">${ic('users')} ${esc(s.note)}</div>` : ''}
        ${s.criteria.length ? `<button type="button" class="btn sm ghost crit-toggle" aria-expanded="false">${ic('list')} Chi tiết</button>` : ''}</div></div>
      <div class="crit-list" hidden>${s.criteria.map((c) => `<div class="crit ${c.passed ? 'pass' : 'fail'}"><div class="crit-head">
          <span>${c.passed ? '✔' : '✘'} ${esc(c.description)}${c.hard ? ' <em class="hard-tag">Bắt buộc</em>' : ''}</span>
          <span class="pts">${c.passed ? 'Đạt' : 'Chưa đạt'}</span></div>
          ${c.errors.length ? `<ul>${c.errors.map((e) => `<li>${esc(e)}</li>`).join('')}</ul>` : ''}</div>`).join('')}</div>`;
    const tg = body.querySelector('.crit-toggle');
    if (tg) {
      tg.onclick = () => {
        const list = body.querySelector('.crit-list');
        list.hidden = !list.hidden;
        tg.setAttribute('aria-expanded', String(!list.hidden));
        tg.innerHTML = `${ic('list')} ${list.hidden ? 'Chi tiết' : 'Thu gọn'}`;
      };
    }
  }

  // ---------------- Lịch sử (bài đang chọn) ----------------
  async function loadHistory(showLatest) {
    if (!current) return;
    const ex = current.id;
    let rows;
    try { rows = await api(`/api/my/submissions?exercise=${ex}`); } catch { return; }
    if (!current || current.id !== ex) return;
    $('#hist-card').hidden = !rows.length;
    $('#hist').innerHTML = rows.map((r) => `<li data-token="${r.token}">
      <span class="t">${esc(r.created_at.slice(8, 10))}/${esc(r.created_at.slice(5, 7))} ${esc(r.created_at.slice(11, 16))}</span>
      ${r.status === 'done' ? (() => { const g = window.gradeOf(r.score, r.max_score); return `<b class="grade-pill ${g.cls}">${g.letter}</b>`; })()
        : r.status === 'error' ? '<span class="pill error">Lỗi</span>' : '<span class="pill queued">Đang chấm</span>'}
      </li>`).join('');
    if (showLatest) {
      clearTimeout(pollTimer);
      if (rows.length) watch(rows[0].token); else $('#result-card').hidden = true;
    }
  }
  $('#hist').addEventListener('click', (e) => {
    const li = e.target.closest('li[data-token]');
    if (li) watch(li.dataset.token);
  });

  // ---------------- Khởi động ----------------
  fetch('/api/me').then((r) => r.json()).then((d) => (d.user ? showApp(d.user) : showLogin()))
    .catch(showLogin);
})();
