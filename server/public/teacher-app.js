(() => {
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => [...document.querySelectorAll(s)];
  const ic = window.ic;
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = (v) => (v == null ? '–' : (Math.round(v * 100) / 100).toLocaleString('vi-VN'));
  // điểm quy về thang 10, tô màu theo mức A–F (grade.js)
  const g10 = (score, max) => window.gradeOf(score, max);
  const score10 = (score, max) => { const g = g10(score, max); return `<b class="grade-pill ${g.cls}" title="${num(score)}/${num(max)} · mức ${g.letter}">${num(g.v10)}</b>`; };
  const ST = { queued: 'Đang chờ', grading: 'Đang chấm', done: 'Đã chấm', error: 'Lỗi' };
  const dt = (s) => (s ? `${s.slice(8, 10)}/${s.slice(5, 7)} ${s.slice(11, 16)}` : '–');

  async function api(url, opts = {}) {
    const r = await fetch(`/api/teacher${url}`, opts);
    if (r.status === 401 && !url.startsWith('/login')) { showLogin(); throw new Error('Chưa đăng nhập'); }
    const ct = r.headers.get('content-type') || '';
    const data = ct.includes('json') ? await r.json() : await r.text();
    if (!r.ok) throw new Error((data && data.error) || `Lỗi ${r.status}`);
    return data;
  }
  const json = (method, body) => ({ method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });

  // ---------------- Hộp thoại ----------------
  function openDialog(title, html, foot) {
    $('#dlg-title').textContent = title;
    $('#dlg-body').innerHTML = html;
    $('#dlg-foot').hidden = !foot;
    $('#dlg-foot').innerHTML = foot || '';
    if (!$('#dlg').open) $('#dlg').showModal();
  }
  const closeDialog = () => $('#dlg').close();

  function pick(accept) {
    return new Promise((res) => {
      const inp = $('#hidden-file');
      inp.value = '';
      inp.accept = accept;
      inp.onchange = () => res(inp.files[0] || null);
      inp.click();
    });
  }

  function downloadCsv(name, rows) {
    const csv = '﻿' + rows.map((r) => r.map((x) => `"${String(x ?? '').replace(/"/g, '""')}"`).join(',')).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    a.download = name;
    a.click();
  }

  // ---------------- Biểu tượng tĩnh ----------------
  // Mỗi loại (Word / Excel / PowerPoint) có 3 bộ bài: thực hành (th) · kiểm tra (kt) · thi KTHP (thi)
  // loại bài do máy chủ báo (/types.js): AutoCAD, Python chỉ có khi máy này có thư mục bộ bài
  const TYPES = window.CHAM_TYPES || [['word', 'Word'], ['excel', 'Excel'], ['ppt', 'PowerPoint'], ['quiz', 'Trắc nghiệm']];
  const isPl = (t) => t === 'cad' || t === 'python';   // loại chỉ chấm theo kịch bản
  const TYPE_NAME = Object.fromEntries(TYPES);
  const KINDS = [['th', 'Thực hành'], ['kt', 'Kiểm tra'], ['thi', 'Thi KTHP']];
  const KIND_NAME = Object.fromEntries(KINDS);
  const SET_KEYS = TYPES.flatMap(([t]) => KINDS.map(([k]) => `${t}-${k}`));
  // Trắc nghiệm: bộ "thực hành" gọi là Ôn tập
  const QUIZ_KIND = { th: 'Ôn tập', kt: 'Kiểm tra', thi: 'Thi' };
  const kindName = (t, k) => (t === 'quiz' ? QUIZ_KIND[k] : KIND_NAME[k]);
  const setLabel = (key) => { const [t, k] = key.split('-'); return t === 'quiz' ? `${QUIZ_KIND[k]} trắc nghiệm` : `${KIND_NAME[k]} ${TYPE_NAME[t]}`; };
  // tiền tố mã bài của từng bộ (giữ đồng bộ với server/config.js)
  const PREFIX = { 'word-th': ['W', 0], 'word-kt': ['KTW', 2], 'word-thi': ['KTHPW', 2], 'excel-th': ['E', 2],
    'excel-kt': ['KTE', 2], 'excel-thi': ['KTHP', 2], 'ppt-th': ['PP', 0], 'ppt-kt': ['KTP', 2], 'ppt-thi': ['KTHPP', 2],
    'quiz-th': ['TN', 0], 'quiz-kt': ['KTTN', 2], 'quiz-thi': ['THITN', 2],
    'cad-th': ['CAD', 0], 'cad-kt': ['KTCAD', 2], 'cad-thi': ['THICAD', 2],
    'python-th': ['PY', 0], 'python-kt': ['KTPY', 2], 'python-thi': ['THIPY', 2] };
  const LIST_URL = { word: '/exercises', excel: '/excel', ppt: '/ppt', quiz: '/quiz', cad: '/plugin', python: '/plugin' };

  const NAV = { overview: ['home', 'Tổng quan'], course: ['route', 'Lộ trình môn học'] };
  // Giảng dạy (lộ trình học liệu theo chương) đứng đầu – quy trình: dạy → thực hành → chấm → kiểm tra
  const NAV_GROUPS = [['', ['overview']], ['Giảng dạy', ['course'], 'book']];
  TYPES.forEach(([t, tn]) => {
    const pages = KINDS.map(([k]) => {
      NAV[`m-${t}-${k}`] = [t, t === 'quiz' ? `Điểm ${QUIZ_KIND[k].toLowerCase()} trắc nghiệm`
        : `Điểm ${KIND_NAME[k].toLowerCase()} ${tn}`.replace('thi kthp', 'thi KTHP')];
      return `m-${t}-${k}`;
    });
    NAV[`c-${t}`] = ['criteria', t === 'quiz' ? 'Quản lý đề trắc nghiệm' : isPl(t) ? `Quản lý bài ${tn}` : `Quản lý tiêu chí ${tn}`];
    NAV_GROUPS.push([tn, [...pages, `c-${t}`], t]);
  });
  Object.assign(NAV, { screen: ['monitor', 'Chiếu màn hình'], scores: ['list', 'Lịch sử nộp'],
    students: ['users', 'Sinh viên'], system: ['settings', 'Cài đặt'] });
  // Chiếu màn hình, Lịch sử nộp, Sinh viên, Cài đặt: trên thanh trên (không ở thanh bên)
  const TOP_PAGES = ['screen', 'scores', 'students', 'system'];
  $('#top-nav').innerHTML = TOP_PAGES.map((p) => `<a href="#${p}" data-page="${p}" title="${NAV[p][1]}">${ic(NAV[p][0])}<span>${NAV[p][1]}</span></a>`).join('');
  $('#top-nav').addEventListener('click', (e) => { const a = e.target.closest('a[data-page]'); if (a) { e.preventDefault(); go(a.dataset.page); } });
  $('#nav').innerHTML = NAV_GROUPS.map(([sec, pages, t]) => (sec ? `<div class="nav-sec">${t ? ic(t) : ''}${sec}</div>` : '')
    + pages.map((p) => `<button class="nav-item" data-page="${p}">${ic(NAV[p][0])}<span>${NAV[p][1]}</span></button>`).join('')).join('');
  const sectionOf = (p) => (p.startsWith('m-') ? 'matrix' : p.startsWith('c-') ? 'exercises' : p);

  // Trạng thái mở/đóng các bộ bài với sinh viên (Cài đặt) – hiện chấm xanh cạnh mục bảng điểm đang mở
  let ACC = {};
  async function refreshAccess() {
    const list = await api('/access');
    ACC = Object.fromEntries(list.map((x) => [x.key, x]));
    SET_KEYS.forEach((k) => {
      const b = $(`#nav [data-page="m-${k}"]`);
      if (!b) return;
      b.querySelector('.acc-dot')?.remove();
      if (ACC[k] && ACC[k].open) b.insertAdjacentHTML('beforeend', '<span class="acc-dot" title="Sinh viên đang làm được"></span>');
    });
    return list;
  }
  const accessPill = (key) => (ACC[key] && ACC[key].open
    ? '<button class="pill ok link" data-goto="system" title="Đổi ở Cài đặt">● Sinh viên đang làm được</button>'
    : '<button class="pill off link" data-goto="system" title="Mở ở Cài đặt">Đang đóng với sinh viên</button>');
  $('#btn-logout').innerHTML = ic('logout');
  $('#lnk-student').innerHTML = `${ic('eye')}<span>Trang SV</span>`;
  $('#btn-export').innerHTML = `${ic('download')} Xuất Excel`;
  $('#s-ic').innerHTML = ic('search');
  $('#s-ic2').innerHTML = ic('search');
  $('#s-ic3').innerHTML = ic('search');
  $('#mx-export').innerHTML = `${ic('download')} Xuất Excel`;
  $('#btn-add-ex').innerHTML = `${ic('plus')} Thêm bài`;
  $('#btn-help').innerHTML = ic('help');
  $('#btn-close-editor').innerHTML = ic('x');
  $('#btn-draft').innerHTML = `${ic('wand')} Sinh tự động`;
  $('#btn-regrade-all').innerHTML = `${ic('refresh')} Chấm lại bài đã nộp`;
  $('#btn-import').innerHTML = `${ic('upload')} Nhập danh sách`;
  $('#btn-add-st').innerHTML = `${ic('plus')} Thêm sinh viên`;
  $('[data-bulk=lock]').innerHTML = `${ic('lock')} Khóa`;
  $('[data-bulk=unlock]').innerHTML = `${ic('unlock')} Mở`;
  $('[data-bulk=reset]').innerHTML = `${ic('key')} Đặt lại MK`;
  $('[data-bulk=delete]').innerHTML = `${ic('trash')} Xóa`;
  $('#prev').innerHTML = '‹';
  $('#next').innerHTML = '›';
  $('#dlg-close').innerHTML = ic('x');
  $('#dlg-close').onclick = closeDialog;

  // ---------------- Đăng nhập / điều hướng ----------------
  function showLogin() {
    $('#login-view').hidden = false;
    $('#app-view').hidden = true;
    $('#login-pw').focus();
  }
  function showApp(mustChange) {
    $('#login-view').hidden = true;
    $('#app-view').hidden = false;
    const mc = $('#must-change');
    mc.hidden = !mustChange;
    mc.innerHTML = `${ic('alert')} Đang dùng mật khẩu mặc định – <button class="link" data-goto="system">đổi ngay</button>`;
    refreshAccess().catch(() => {}).finally(() => go(location.hash.slice(1) || 'overview'));
    refreshGrader();
    pollQa();
  }
  $('#login-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    $('#login-msg').textContent = '';
    try {
      const r = await api('/login', json('POST', { password: $('#login-pw').value }));
      $('#login-pw').value = '';
      showApp(r.mustChange);
    } catch (err) { $('#login-msg').textContent = err.message; }
  });
  $('#btn-logout').onclick = async () => { await api('/logout', { method: 'POST' }); showLogin(); };

  const LOADERS = {};
  function go(page) {
    if (/^m-(word|excel|ppt|quiz)$/.test(page)) page += '-th';      // liên kết cũ
    if (page === 'exercises') page = 'c-word';
    if (!NAV[page]) page = 'overview';
    history.replaceState(null, '', `#${page}`);
    $$('#nav .nav-item').forEach((b) => b.classList.toggle('active', b.dataset.page === page));
    $$('#top-nav a').forEach((a) => a.classList.toggle('active', a.dataset.page === page));
    [...new Set(Object.keys(NAV).map(sectionOf))].forEach((sec) => { $(`#pg-${sec}`).hidden = sec !== sectionOf(page); });
    if (LOADERS[page]) LOADERS[page]().catch((err) => console.error(err));
  }
  $('#nav').addEventListener('click', (e) => { const b = e.target.closest('.nav-item'); if (b) go(b.dataset.page); });
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-goto]'); if (b) go(b.dataset.goto); });

  let graderTimer;
  async function refreshGrader() {
    clearTimeout(graderTimer);
    try {
      const r = await (await fetch('/api/status')).json();
      const el = $('#grader-state');
      el.querySelector('.dot').className = `dot ${r.grader ? 'on' : 'off'}`;
      el.querySelector('span:last-child').textContent = r.queue.waiting + r.queue.grading
        ? `${r.queue.grading} đang chấm · ${r.queue.waiting} chờ` : (r.grader ? 'Sẵn sàng' : 'Mất kết nối');
    } catch { /* bỏ qua */ }
    graderTimer = setTimeout(refreshGrader, 5000);
  }

  // =====================================================================
  //  Tổng quan
  // =====================================================================
  LOADERS.overview = async () => {
    const d = await api('/overview');
    const tile = (icon, cls, val, label) => `<div class="stat"><div class="ic ${cls}">${ic(icon)}</div><div><b>${val}</b><span>${label}</span></div></div>`;
    $('#ov-stats').innerHTML = tile('users', '', d.students, 'Sinh viên')
      + tile('book', 'nowrap', [d.word, d.excel, d.ppt, d.quiz || 0].join('<i class="sep">·</i>'), 'Word · Excel · PPT · TN')
      + tile('eye', 'g', `${d.sets.filter((x) => x.open).length}/${d.sets.length}`, 'Phần SV được làm')
      + tile('upload', 'g', d.today, 'Nộp hôm nay')
      + tile('chart', 'y', num(d.avg), 'Điểm TB')
      + tile('clock', d.queue.waiting ? 'y' : 'g', d.queue.waiting + d.queue.grading, 'Chờ chấm')
      + tile('alert', d.errors ? 'r' : 'g', d.errors, 'Bài lỗi');
    $('#ov-recent').innerHTML = d.recent.map((r) => `<tr>
      <td class="sub">${dt(r.created_at)}</td><td><b>${esc(r.student_name)}</b><div class="sub">${esc(r.student_code)} · ${esc(r.class_name)}</div></td>
      <td>${r.exercise}</td><td class="num">${r.status === 'done' ? score10(r.score, r.max_score) : ''}</td>
      <td><span class="pill ${r.status}">${ST[r.status]}</span></td></tr>`).join('')
      || '<tr><td class="empty">Chưa có bài nộp</td></tr>';
  };

  // =====================================================================
  //  Bảng điểm
  // =====================================================================
  let offset = 0;
  const LIMIT = 50;
  let scoreTimer = null;

  async function loadFilters() {
    const [cls, ...lists] = await Promise.all([api('/classes'),
      ...SET_KEYS.map((k) => api(`${LIST_URL[k.split('-')[0]]}?set=${k}`))]);
    const opt = (label, l) => (l.length ? `<optgroup label="${label}">${l.map((e) => `<option>${e.id}</option>`).join('')}</optgroup>` : '');
    const curEx = $('#f-ex').value;
    $('#f-ex').innerHTML = `<option value="">Mọi bài</option>${SET_KEYS.map((k, i) => opt(setLabel(k), lists[i])).join('')}`;
    $('#f-ex').value = curEx;
    const curC = $('#f-class').value;
    $('#f-class').innerHTML = `<option value="">Mọi lớp</option>${cls.map((c) => `<option>${esc(c)}</option>`).join('')}`;
    $('#f-class').value = curC;
  }

  function filterParams() {
    const p = new URLSearchParams();
    const add = (k, v) => { if (v) p.set(k, v); };
    add('exercise', $('#f-ex').value);
    add('class', $('#f-class').value);
    add('mode', $('#f-mode').value);
    add('status', $('#f-status').value);
    add('from', $('#f-from').value);
    add('to', $('#f-to').value);
    add('q', $('#f-q').value.trim());
    return p;
  }

  async function loadScores() {
    clearTimeout(scoreTimer);
    const p = filterParams();
    p.set('limit', LIMIT);
    p.set('offset', offset);
    const d = await api(`/submissions?${p}`);
    const s = d.stats;
    $('#sc-stats').innerHTML = `<span>${d.total} dòng</span>`
      + (s.n ? `<span>· TB <b>${num(s.avg)}</b></span><span>· cao nhất <b>${num(s.max)}</b></span><span>· thấp nhất <b>${num(s.min)}</b></span>` : '');
    $('#rows').innerHTML = d.rows.map((r) => `<tr>
      <td class="sub">${dt(r.created_at)}</td><td class="mono">${esc(r.student_code)}</td><td>${esc(r.student_name)}</td>
      <td>${esc(r.class_name)}</td><td>${r.exercise}</td>
      <td class="num">${r.status === 'done' ? `${score10(r.score, r.max_score)}<span class="sub">/10</span>` : ''}</td>
      <td><span class="pill ${r.status}" title="${esc(r.error || '')}">${ST[r.status]}${r.position ? ' #' + r.position : ''}</span></td>
      <td class="actions">
        <button class="btn ghost icon" data-act="view" data-id="${r.id}" title="Chi tiết">${ic('eye')}</button>
        <a class="btn ghost icon" href="/api/teacher/submissions/${r.id}/file" title="Tải bài làm">${ic('download')}</a>
        <button class="btn ghost icon" data-act="regrade" data-id="${r.id}" title="Chấm lại">${ic('refresh')}</button>
        <button class="btn ghost icon danger" data-act="delete" data-id="${r.id}" title="Xóa">${ic('trash')}</button>
      </td></tr>`).join('') || '<tr><td colspan="8" class="empty">Không có dữ liệu</td></tr>';
    $('#page-info').textContent = d.total ? `${offset + 1}–${Math.min(offset + LIMIT, d.total)} / ${d.total}` : '';
    $('#prev').disabled = offset === 0;
    $('#next').disabled = offset + LIMIT >= d.total;
    if (d.rows.some((r) => r.status === 'queued' || r.status === 'grading')) {
      scoreTimer = setTimeout(() => { if (!$('#pg-scores').hidden) loadScores(); }, 3000);
    }
  }
  LOADERS.scores = async () => { await loadFilters(); await loadScores(); };

  let qTimer;
  $('#filter-form').addEventListener('input', (e) => {
    clearTimeout(qTimer);
    qTimer = setTimeout(() => { offset = 0; loadScores(); }, e.target.id === 'f-q' ? 350 : 0);
  });
  $('#filter-form').addEventListener('submit', (e) => e.preventDefault());
  $('#prev').onclick = () => { offset = Math.max(0, offset - LIMIT); loadScores(); };
  $('#next').onclick = () => { offset += LIMIT; loadScores(); };
  $('#btn-export').onclick = () => { window.location = `/api/teacher/export.xlsx?${filterParams()}`; };

  $('#rows').addEventListener('click', async (e) => {
    const b = e.target.closest('button[data-act]');
    if (!b) return;
    const id = b.dataset.id;
    try {
      if (b.dataset.act === 'view') return showDetail(id);
      if (b.dataset.act === 'regrade') await api(`/submissions/${id}/regrade`, { method: 'POST' });
      if (b.dataset.act === 'delete') {
        if (!confirm('Xóa bài nộp này?')) return;
        await api(`/submissions/${id}`, { method: 'DELETE' });
      }
      loadScores();
    } catch (err) { alert(err.message); }
  });

  function resultHtml(s) {
    let html = '';
    if (s.status === 'error') html += `<div class="status error">${esc(s.error)}</div>`;
    if (s.status === 'queued' || s.status === 'grading') html += `<div class="status"><span class="spinner"></span>${ST[s.status]}</div>`;
    if (s.result) {
      const r = s.result;
      const gg = g10(r.score, r.max_score);
      html += `<div class="score-ring"><div class="ring" style="--p:${Math.round(gg.v10 * 10)};--c:${gg.color}"><span style="color:${gg.color}">${num(gg.v10)}</span></div>
        <div><b>${num(gg.v10)} / 10</b> <span class="grade-pill ${gg.cls}">${gg.letter}</span>${r.max_score !== 10 ? `<span class="muted"> (${num(r.score)}/${num(r.max_score)})</span>` : ''}<div class="muted">${r.criteria.filter((c) => c.passed).length}/${r.criteria.length} tiêu chí đạt</div></div></div>`;
      html += r.criteria.map((c) => `<div class="crit ${c.passed ? 'pass' : 'fail'}"><div class="crit-head">
        <span>${c.passed ? '✔' : '✘'} ${esc(c.description)} <span class="muted">(${c.ok}/${c.checked})</span></span>
        <span class="pts">${num(c.earned)}/${num(c.points)}</span></div>
        ${c.errors.length ? `<ul>${c.errors.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>` : ''}</div>`).join('');
    }
    return html;
  }

  async function showDetail(id) {
    const s = await api(`/submissions/${id}`);
    let html = `<p class="muted" style="margin-top:0">${esc(s.student_name)} · ${esc(s.student_code)} · ${esc(s.class_name)} · ${esc(s.original_name)}
      <br>${dt(s.created_at)}${s.finished_at ? ` → ${dt(s.finished_at)}` : ''} · ${esc(s.client_ip || '')}</p>`;
    if (s.status === 'error') html += `<div class="status error">${esc(s.error)}</div>`;
    if (s.result) {
      const r = s.result;
      const gg = g10(r.score, r.max_score);
      html += `<div class="score-ring"><div class="ring" style="--p:${Math.round(gg.v10 * 10)};--c:${gg.color}"><span style="color:${gg.color}">${num(gg.v10)}</span></div>
        <div><b>${num(gg.v10)} / 10</b> <span class="grade-pill ${gg.cls}">${gg.letter}</span>${r.max_score !== 10 ? `<span class="muted"> (${num(r.score)}/${num(r.max_score)})</span>` : ''}</div></div>`;
      html += r.criteria.map((c) => `<div class="crit ${c.passed ? 'pass' : 'fail'}"><div class="crit-head">
        <span>${c.passed ? '✔' : '✘'} ${esc(c.description)} <span class="muted">(${c.ok}/${c.checked})</span></span>
        <span class="pts">${num(c.earned)}/${num(c.points)}</span></div>
        ${c.errors.length ? `<ul>${c.errors.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>` : ''}</div>`).join('');
    }
    openDialog(`${s.exercise} · ${ST[s.status]}`, html);
  }

  // =====================================================================
  //  Bảng điểm ma trận: Word / Excel / PPTX
  // =====================================================================
  let mxSet = 'word-th';
  let mxData = null;
  let mxFilter = 'all';
  const mxTitle = () => NAV[`m-${mxSet}`][1];
  const MX_LEGEND = $('#mx-legend').innerHTML;   // chú thích bảng thực hành (ma trận)
  SET_KEYS.forEach((k) => { LOADERS[`m-${k}`] = () => { mxSet = k; return loadMatrix(true); }; });

  async function loadMatrix(withClasses) {
    $('#mx-title').textContent = mxTitle();
    $('#mx-access').innerHTML = accessPill(mxSet);
    if (withClasses) {
      const cls = await api('/students/classes');
      const cur = $('#mx-class').value;
      $('#mx-class').innerHTML = `<option value="">Mọi lớp</option>${cls.map((c) => `<option value="${esc(c.c)}">Lớp ${esc(c.c || '(chưa có)')} (${c.n} SV)</option>`).join('')}`;
      $('#mx-class').value = cur;
    }
    mxData = await api(`/matrix?set=${mxSet}&class=${encodeURIComponent($('#mx-class').value)}`);
    const st = mxData.stats;
    const tile = (val, sub, label) => `<div class="stat"><div><b>${val}${sub ? `<small class="muted" style="font-size:14px"> / ${sub}</small>` : ''}</b><span>${label}</span></div></div>`;
    const exam = mxData.mode === 'exam';
    $('#mx-legend').innerHTML = exam
      ? 'Mỗi sinh viên làm <b>1 đề được phát</b> · Điểm = điểm <b>cao nhất</b> các lần nộp, quy về thang 10 · bấm điểm hoặc tên để xem các lần nộp'
      : MX_LEGEND;
    $('#mx-hint').textContent = exam ? 'Bấm điểm hoặc tên sinh viên để xem các lần nộp, chấm lại'
      : 'Bấm ô điểm để xem các lần chấm · bấm tên bài để chấm lại';
    $$('#mx-filter [data-f=done]').forEach((b) => { b.textContent = exam ? 'Đã có điểm' : 'Đã làm bài'; });
    $$('#mx-filter [data-f=none]').forEach((b) => { b.textContent = exam ? 'Chưa nộp' : 'Chưa làm bài nào'; });
    if (exam) {
      const L = st.letters;
      $('#mx-stats').innerHTML = tile(st.assigned, st.students, 'sinh viên đã có đề')
        + tile(st.submitted, st.assigned || st.students, 'đã nộp bài')
        + `<div class="stat"><div><b>${st.avg10 == null ? '–' : `<i class="grade-pill ${g10(st.avg10, 10).cls}">${num(st.avg10)}</i>`}</b><span>điểm trung bình (thang 10)</span></div></div>`
        + `<div class="stat mx-letters"><div><b>${['A', 'B', 'C', 'D', 'F'].map((l) => `<i class="grade-pill gr-${l}" title="Mức ${l}: ${L[l]} sinh viên">${l}: ${L[l]}</i>`).join('')}</b><span>phân bố điểm chữ</span></div></div>`
        + (st.errors ? tile(st.errors, '', 'bài lỗi đọc file') : '');
      return renderMatrix();
    }
    $('#mx-stats').innerHTML = tile(st.students_done, st.students, 'sinh viên đã làm bài')
      + tile(st.submissions, '', `lượt nộp (${mxData.exercises.length} bài)`)
      + tile(num(st.avg_total), mxData.max_total, 'tổng điểm trung bình')
      + tile(st.errors, '', 'bài lỗi đọc file')
      + tile(st.grading, '', 'bài đang chấm');
    renderMatrix();
  }

  // Bảng điểm kiểm tra / thi KTHP: 1 dòng / sinh viên (đề được phát, điểm, số lần nộp)
  const EXAM_ST = { unassigned: ['off', 'Chưa phát đề'], none: ['off', 'Chưa nộp'], grading: ['queued', 'Đang chấm'],
    error: ['bad', 'Bài lỗi'], done: ['ok', 'Đã chấm'] };
  function renderExam(m) {
    const q = $('#mx-q').value.trim().toLowerCase();
    const rows = m.students.filter((s) => {
      if (q && !(`${s.full_name} ${s.username}`.toLowerCase().includes(q))) return false;
      if (mxFilter === 'done') return s.v10 !== null;
      if (mxFilter === 'none') return !s.n;
      if (mxFilter === 'error') return s.has_error;
      if (mxFilter === 'grading') return s.grading;
      return true;
    });
    // căn lề như nhau cho tiêu đề và nội dung: chữ căn trái, điểm / điểm chữ / lần nộp căn giữa
    $('#mx-table').className = 'mx mx-exam';
    const head = `<thead><tr><th class="c-no">#</th><th class="c-name">Sinh viên</th><th>Lớp</th><th>Đề</th>
      <th class="ctr">Điểm /10</th><th class="ctr">Điểm chữ</th><th class="ctr">Lần nộp</th><th>Nộp lần cuối</th><th>Trạng thái</th></tr></thead>`;
    const body = rows.map((s, i) => {
      const [pc, pt] = EXAM_ST[s.status];
      const g = s.v10 !== null ? g10(s.v10, 10) : null;
      return `<tr data-sid="${s.id}">
        <td class="c-no">${i + 1}</td>
        <td class="c-name"><span class="mx-name" data-act="student">${esc(s.full_name)}</span><span class="mx-code">${esc(s.username)}</span>
          ${s.active ? '' : '<span class="pill off" style="margin-left:6px">Khóa</span>'}</td>
        <td>${esc(s.class_name)}</td>
        <td>${s.exercise ? `<b>${esc(s.exercise)}</b>${s.other_exercise ? ` <span class="pill off" title="Đề đang phát: ${esc(s.assigned || 'chưa có')}">đề cũ</span>` : ''}` : '<span class="muted">–</span>'}</td>
        <td class="ctr">${g ? `<button class="mx-cell ${g.cls}" data-ex="${s.exercise}" title="${num(s.best)}/${num(s.max)} · bấm để xem các lần nộp">${num(g.v10)}</button>` : '<span class="muted">–</span>'}</td>
        <td class="ctr">${g ? `<span class="grade-pill ${g.cls}">${g.letter}</span>` : ''}</td>
        <td class="ctr">${s.n || ''}</td>
        <td class="sub">${s.last ? dt(s.last) : ''}</td>
        <td><span class="pill ${pc}">${pt}</span></td></tr>`;
    }).join('');
    $('#mx-table').innerHTML = head + `<tbody>${body || `<tr><td colspan="9" class="empty">${m.students.length ? 'Không có sinh viên phù hợp' : 'Chưa có tài khoản sinh viên – thêm ở mục Sinh viên'}</td></tr>`}</tbody>`;
  }

  function renderMatrix() {
    const m = mxData;
    if (!m) return;
    if (m.mode === 'exam') return renderExam(m);
    $('#mx-table').className = 'mx';
    const q = $('#mx-q').value.trim().toLowerCase();
    const rows = m.students.filter((s) => {
      if (q && !(`${s.full_name} ${s.username}`.toLowerCase().includes(q))) return false;
      if (mxFilter === 'done') return s.done > 0;
      if (mxFilter === 'none') return s.done === 0;
      if (mxFilter === 'error') return s.has_error;
      if (mxFilter === 'grading') return s.grading;
      return true;
    });
    const head = `<thead><tr><th class="c-no">#</th><th class="c-name">Sinh viên</th>
      ${m.exercises.map((e) => `<th class="c-ex" data-ex="${e.id}" title="${esc(e.title || e.id)} – bấm để chấm lại cả cột">${e.id}<small>/10</small></th>`).join('')}
      <th class="c-total">Tổng<small style="display:block;font-weight:400">/${num(m.max_total)}</small></th></tr></thead>`;
    const body = rows.map((s, i) => `<tr data-sid="${s.id}">
      <td class="c-no">${i + 1}</td>
      <td class="c-name"><span class="mx-name" data-act="student">${esc(s.full_name)}</span><span class="mx-code">${esc(s.username)}</span>
        ${s.assigned ? `<span class="pill queued" style="margin-left:6px" title="Đề được phát">${esc(s.assigned)}</span>` : ''}
        ${s.active ? '' : '<span class="pill off" style="margin-left:6px">Khóa</span>'}</td>
      ${m.exercises.map((e) => {
        const c = s.cells[e.id];
        if (!c || !c.n) return '<td class="cell"><span class="mx-cell blank">·</span></td>';
        const n = c.n > 1 ? `<span class="mx-n">${c.n}</span>` : '';
        if (c.best === null) {
          const bad = c.grading ? '<span class="mx-badge run">…</span>' : '<span class="mx-badge err">!</span>';
          return `<td class="cell"><button class="mx-cell" data-ex="${e.id}" title="${c.n} lần nộp">${bad}${n}</button></td>`;
        }
        const g = g10(c.best, c.max);
        return `<td class="cell"><button class="mx-cell ${g.cls}" data-ex="${e.id}"
          title="Cao nhất ${num(c.best)}/${num(c.max)} → ${num(g.v10)}/10 (mức ${g.letter}) · ${c.n} lần nộp${c.grading ? ' · đang chấm' : ''}">${num(g.v10)}${n}</button></td>`;
      }).join('')}
      <td class="c-total mx-total"><b>${num(s.total)}</b><span class="muted">/${num(m.max_total)}</span></td></tr>`).join('');
    $('#mx-table').innerHTML = head + `<tbody>${body || `<tr><td colspan="${m.exercises.length + 3}" class="empty">${m.students.length ? 'Không có sinh viên phù hợp' : 'Chưa có tài khoản sinh viên – thêm ở mục Sinh viên'}</td></tr>`}</tbody>`;
  }

  $$('#mx-filter button').forEach((b) => {
    b.onclick = () => {
      mxFilter = b.dataset.f;
      $$('#mx-filter button').forEach((x) => x.classList.toggle('active', x === b));
      renderMatrix();
    };
  });
  let mxTimer;
  $('#mx-q').addEventListener('input', () => { clearTimeout(mxTimer); mxTimer = setTimeout(renderMatrix, 200); });
  $('#mx-class').addEventListener('change', () => loadMatrix(false));
  $('#mx-export').onclick = () => { window.location = `/api/teacher/matrix.xlsx?set=${mxSet}&class=${encodeURIComponent($('#mx-class').value)}`; };

  $('#mx-table').addEventListener('click', async (e) => {
    const th = e.target.closest('th.c-ex');
    if (th) {
      const ex = th.dataset.ex;
      if (!confirm(`Chấm lại toàn bộ bài nộp ${ex}?`)) return;
      try {
        const r = await api(`/exercises/${ex}/regrade-all`, { method: 'POST' });
        alert(`Đã xếp hàng chấm lại ${r.count} bài.`);
        loadMatrix(false);
      } catch (err) { alert(err.message); }
      return;
    }
    const tr = e.target.closest('tr[data-sid]');
    if (!tr) return;
    const sid = Number(tr.dataset.sid);
    const cell = e.target.closest('button.mx-cell[data-ex]');
    if (cell) return attemptsDialog(sid, cell.dataset.ex);
    if (e.target.closest('[data-act=student]')) return attemptsDialog(sid, null);
  });

  // Hộp "các lần chấm": danh sách lần nộp + chi tiết lần được chọn
  async function attemptsDialog(sid, ex) {
    const p = new URLSearchParams({ student_id: sid });
    if (ex) p.set('exercise', ex); else p.set('set', mxSet);
    const d = await api(`/attempts?${p}`);
    const s = d.student;
    const best = d.attempts.filter((a) => a.status === 'done').reduce((m, a) => (m && m.score >= a.score ? m : a), null);
    openDialog(`${s.full_name} · ${s.username}${ex ? ` · ${ex}` : ` · ${mxTitle()}`}`, `
      <div class="toolbar" style="margin-bottom:8px">
        <span class="muted">${esc(s.class_name)} · ${d.attempts.length} lần nộp</span>
        ${best ? `<span class="pill">Cao nhất ${score10(best.score, best.max_score)}/10${ex ? '' : ` (${best.exercise})`}</span>` : ''}
      </div>
      <div class="table-wrap"><table class="data" id="att-table">
        <thead><tr><th>#</th><th>Thời gian</th>${ex ? '' : '<th>Bài</th>'}<th>File</th><th class="num">Điểm</th><th>Trạng thái</th><th></th></tr></thead>
        <tbody>${d.attempts.map((a, i) => `<tr class="att-row" data-id="${a.id}">
          <td class="sub">${d.attempts.length - i}</td><td>${dt(a.created_at)}</td>${ex ? '' : `<td><b>${a.exercise}</b></td>`}
          <td class="sub" style="max-width:220px;overflow:hidden;text-overflow:ellipsis">${esc(a.original_name || '')}</td>
          <td class="num">${a.status === 'done' ? `${score10(a.score, a.max_score)}<span class="sub">/10</span>${best && a.id === best.id ? ' ★' : ''}` : ''}</td>
          <td><span class="pill ${a.status}">${ST[a.status]}</span></td>
          <td class="actions">
            <a class="btn ghost icon" href="/api/teacher/submissions/${a.id}/file" title="Tải bài làm">${ic('download')}</a>
            <button class="btn ghost icon" data-act="regrade" title="Chấm lại">${ic('refresh')}</button>
            <button class="btn ghost icon danger" data-act="delete" title="Xóa lần nộp">${ic('trash')}</button>
          </td></tr>`).join('') || `<tr><td colspan="7" class="empty">Chưa nộp lần nào</td></tr>`}</tbody></table></div>
      <div id="att-detail" style="margin-top:14px"></div>`);
    const showAtt = async (id) => {
      $$('#att-table .att-row').forEach((r) => r.classList.toggle('sel', r.dataset.id === String(id)));
      $('#att-detail').innerHTML = '<div class="status"><span class="spinner"></span>Đang tải…</div>';
      const a = await api(`/submissions/${id}`);
      $('#att-detail').innerHTML = `<div class="sec-title" style="margin-top:0">Lần nộp ${dt(a.created_at)} · ${esc(a.original_name || '')}</div>${resultHtml(a)}`;
    };
    $('#att-table').addEventListener('click', async (e) => {
      const tr = e.target.closest('.att-row');
      if (!tr) return;
      const id = Number(tr.dataset.id);
      const b = e.target.closest('button[data-act]');
      try {
        if (b && b.dataset.act === 'regrade') { await api(`/submissions/${id}/regrade`, { method: 'POST' }); return attemptsDialog(sid, ex); }
        if (b && b.dataset.act === 'delete') {
          if (!confirm('Xóa lần nộp này?')) return;
          await api(`/submissions/${id}`, { method: 'DELETE' });
          loadMatrix(false);
          return attemptsDialog(sid, ex);
        }
        if (!e.target.closest('a')) showAtt(id);
      } catch (err) { alert(err.message); }
    });
    const first = best || d.attempts[0];
    if (first) showAtt(first.id);
  }

  // =====================================================================
  //  Bài tập
  // =====================================================================
  let exType = 'word';
  let exKind = 'th';
  let exList = [];
  let editing = null;
  const exSet = () => `${exType}-${exKind}`;
  $$('#ex-kind button').forEach((b) => {
    b.onclick = () => {
      if (b.dataset.kind === exKind) return;
      exKind = b.dataset.kind;
      closeEditor();
      loadEx();
    };
  });
  TYPES.forEach(([t]) => {
    LOADERS[`c-${t}`] = () => {
      if (exType !== t) { exType = t; closeEditor(); }
      return loadEx();
    };
  });

  async function loadEx() {
    $('#ex-title').textContent = NAV[`c-${exType}`][1];
    $$('#ex-kind button').forEach((x) => { x.textContent = kindName(exType, x.dataset.kind).replace(/^Thi$/, 'Thi KTHP'); });
    $$('#ex-kind button').forEach((x) => x.classList.toggle('active', x.dataset.kind === exKind));
    $('#ex-access').innerHTML = accessPill(exSet());
    const key = exSet();
    const list = await api(`${LIST_URL[exType]}?set=${key}`);
    if (key !== exSet()) return;      // đã chuyển bộ khác trong lúc tải
    exList = list;
    $('#ex-rows').innerHTML = exList.map((x) => {
      const vis = x.visible !== false;
      const state = x.plugin || isPl(exType)
        ? (x.error && !x.ready ? `<span class="pill bad" title="${esc(x.error)}">${esc(x.error).slice(0, 40)}</span>`
          : `<span class="pill ok" title="Chấm bằng kịch bản riêng (.cham.json)">Kịch bản · ${x.max_score != null ? `${num(x.max_score)} điểm máy` : 'sẵn sàng'}</span>`)
        : exType === 'quiz'
        ? (x.error ? `<span class="pill bad" title="${esc(x.error)}">Đề lỗi</span>`
          : `<span class="pill ok">${x.rules.questions}/${x.rules.total_bank} câu · ${x.rules.time_limit_min ? `${x.rules.time_limit_min} phút` : 'không giới hạn'}</span>`)
        : exType === 'word'
        ? (x.criteria_error ? '<span class="pill bad">Tiêu chí lỗi</span>' : x.ready ? '<span class="pill ok">Sẵn sàng</span>' : '<span class="pill off">Chưa có tiêu chí</span>')
        : (x.prepared ? '<span class="pill ok">Sẵn sàng</span>' : '<span class="pill queued">Đang chuẩn bị</span>');
      const actions = x.plugin || isPl(exType)
        ? `<button class="btn sm" data-act="pl">${ic('criteria')} Yêu cầu & cách chấm</button>
           <button class="btn ghost icon" data-act="plfile" title="Thay file kịch bản (.cham.json)">${ic('upload')}</button>
           ${x.plugin ? `<a class="btn ghost icon" href="/api/teacher/plugin/${x.id}/file" title="Tải file kịch bản">${ic('download')}</a>` : ''}`
        : exType === 'quiz'
        ? `<button class="btn sm" data-act="qz">${ic('quiz')} Xem đề & thống kê</button>
           <button class="btn ghost icon" data-act="qzfile" title="Thay file đề (.json)">${ic('upload')}</button>
           <a class="btn ghost icon" href="/api/teacher/quiz/${x.id}/file" title="Tải file đề (.json)">${ic('download')}</a>`
        : exType === 'word'
        ? `<button class="btn sm" data-act="crit">${ic('criteria')} Tiêu chí</button>
           <button class="btn ghost icon" data-act="auto" title="Sinh lại tiêu chí tự động">${ic('wand')}</button>
           <button class="btn ghost icon" data-act="key" title="Thay đáp án (.docx)">${ic('upload')}</button>
           <button class="btn ghost icon" data-act="img" title="Ảnh đề có ghi chú">${ic('file')}</button>`
        : exType === 'excel'
          ? `<button class="btn sm" data-act="xl">${ic('criteria')} Chấm & điểm</button>
           <button class="btn ghost icon" data-act="xlfile" title="Thay file .xlsx">${ic('upload')}</button>
           <a class="btn ghost icon" href="/api/teacher/excel/${x.id}/file" title="Tải file gốc">${ic('download')}</a>`
          : `<button class="btn sm" data-act="pp">${ic('criteria')} Chấm & điểm</button>
           <button class="btn ghost icon" data-act="ppfile" title="Thay file .pptx">${ic('upload')}</button>
           <a class="btn ghost icon" href="/api/teacher/ppt/${x.id}/file" title="Tải file gốc">${ic('download')}</a>
           <a class="btn ghost icon" href="/api/exercises/${x.id}/media" title="Ảnh dùng trong bài (zip)">${ic('image')}</a>`;
      return `<tr data-id="${x.id}">
        <td><b>${x.id}</b></td>
        <td><button class="link" data-act="rename" title="Đổi tên">${esc(x.title) || '<span class="muted">Đặt tên…</span>'}</button></td>
        <td>${state}${vis ? '' : ' <span class="pill off">Ẩn</span>'}</td>
        <td class="num">${x.submissions}</td>
        <td class="actions">${actions}
          <button class="btn ghost icon" data-act="vis" title="${vis ? 'Đang hiện – bấm để ẩn' : 'Đang ẩn – bấm để hiện'}">${ic(vis ? 'eye' : 'eyeoff')}</button>
          <button class="btn ghost icon" data-act="regrade" title="Chấm lại bài đã nộp">${ic('refresh')}</button>
          <button class="btn ghost icon danger" data-act="del" title="Xóa bài">${ic('trash')}</button></td></tr>`;
    }).join('') || '<tr><td colspan="5" class="empty">Chưa có bài. Bấm "Thêm bài".</td></tr>';
  }

  $('#ex-rows').addEventListener('click', async (e) => {
    const b = e.target.closest('[data-act]');
    if (!b || b.tagName === 'A') return;
    const ex = b.closest('tr').dataset.id;
    const x = exList.find((i) => i.id === ex);
    try {
      switch (b.dataset.act) {
        case 'rename': {
          const t = prompt(`Tên bài ${ex}:`, x.title || '');
          if (t === null) return;
          await api(`/exercises/${ex}/meta`, json('PUT', { title: t }));
          break;
        }
        case 'vis': await api(`/exercises/${ex}/meta`, json('PUT', { visible: x.visible === false })); break;
        case 'crit': return openEditor(ex);
        case 'auto': {
          if (!confirm(`Sinh lại tiêu chí ${ex} tự động từ đáp án? Tiêu chí cũ được sao lưu.`)) return;
          const r = await api(`/exercises/${ex}/auto-criteria`, { method: 'POST' });
          alert(`Đã tạo ${r.criteria} tiêu chí.`);
          if (editing === ex) openEditor(ex);
          break;
        }
        case 'qz': return quizDialog(ex);
        case 'pl': return pluginDialog(ex);
        case 'key': case 'img': case 'xlfile': case 'ppfile': case 'qzfile': case 'plfile': {
          const act = b.dataset.act;
          const f = await pick({ key: '.docx', img: '.jpg,.jpeg,.png,.gif', xlfile: '.xlsx', ppfile: '.pptx', qzfile: '.json', plfile: '.json' }[act]);
          if (!f) return;
          const fd = new FormData();
          fd.append('file', f);
          const url = { key: `/exercises/${ex}/answer-key`, img: `/exercises/${ex}/image`,
            xlfile: `/excel/${ex}/file`, ppfile: `/ppt/${ex}/file`, qzfile: `/quiz/${ex}/file`, plfile: `/plugin/${ex}/file` }[act];
          await api(url, { method: 'POST', body: fd });
          if (act === 'key' && confirm('Đã thay đáp án. Sinh lại tiêu chí tự động?')) {
            await api(`/exercises/${ex}/auto-criteria`, { method: 'POST' });
          }
          if (act === 'xlfile' || act === 'ppfile') setTimeout(loadEx, 6000);
          break;
        }
        case 'xl': return excelDialog(ex);
        case 'pp': return pptDialog(ex);
        case 'regrade': {
          if (!confirm(`Chấm lại mọi bài nộp ${ex}?`)) return;
          const r = await api(`/exercises/${ex}/regrade-all`, { method: 'POST' });
          alert(`Đã xếp hàng ${r.count} bài.`);
          return;
        }
        case 'del':
          if (!confirm(`Xóa bài ${ex}? File chuyển vào backup, bài đã nộp vẫn giữ.`)) return;
          await api(`/exercises/${ex}`, { method: 'DELETE' });
          if (editing === ex) closeEditor();
          break;
        default: return;
      }
      loadEx();
    } catch (err) { alert(err.message); }
  });

  // ---- Thêm bài ----
  $('#btn-add-ex').onclick = () => {
    const word = exType === 'word';
    const isPp = exType === 'ppt';
    const isQz = exType === 'quiz';
    const isP = isPl(exType);
    const setKey = exSet();
    const [pf, pad] = PREFIX[setKey];
    openDialog(`Thêm bài · ${setLabel(setKey)}`, `
      <form id="add-ex-form" class="form-grid">
        <label>Mã bài<input name="id" placeholder="Tự động (${pf}${String(1).padStart(pad, '0')}, ${pf}${String(2).padStart(pad, '0')}…)"></label>
        <label>Tên bài<input name="title" placeholder="vd: Biên bản"></label>
        <label class="full">${isP ? 'File kịch bản chấm (.cham.json)' : word ? 'File đáp án (.docx)' : isPp ? 'Bản trình chiếu mẫu (.pptx)' : isQz ? 'File đề trắc nghiệm (.json)' : 'File .xlsx (sheet 1 đáp án · 2 bảng thô · 3 câu hỏi)'}
          <span class="drop-mini">${ic('upload')}<input type="file" name="file" accept="${isP ? '.json' : word ? '.docx' : isPp ? '.pptx' : isQz ? '.json' : '.xlsx'}"></span></label>
        <p class="muted full" style="margin:0">${isP ? 'JSON: { title, description, accept, command: ["script.py", …], requirements, gv } – script đặt trong data/cham_rieng.' : word ? 'Tiêu chí sinh tự động từ đáp án.' : isPp ? 'Tiêu chí sinh tự động từ bản mẫu.'
    : isQz ? 'JSON: { title, time_limit_min, draw, questions: [{ q, options, answer }] } – xem data/TRAC_NGHIEM/README.md.' : 'Ô cần chấm được xác định tự động.'}</p>
        <span class="msg error full" id="add-msg"></span>
      </form>`, `<button class="btn primary" id="add-ok">${ic('check')} Tạo bài</button>`);
    $('#add-ok').onclick = async () => {
      const f = $('#add-ex-form');
      if (!f.file.files[0]) { $('#add-msg').textContent = 'Chọn file'; return; }
      $('#add-ok').disabled = true;
      $('#add-msg').className = 'msg full';
      $('#add-msg').textContent = 'Đang xử lý…';
      try {
        let id = f.id.value.trim().toUpperCase();
        if (word && !isP) {
          const fd = new FormData();
          fd.append('id', id);
          fd.append('set', setKey);
          fd.append('title', f.title.value.trim());
          fd.append('file', f.file.files[0]);
          id = (await api('/exercises', { method: 'POST', body: fd })).id;
        } else {
          if (!id) {
            const nums = exList.map((e) => Number(e.id.slice(pf.length))).filter(Number.isFinite);
            id = `${pf}${String((nums.length ? Math.max(...nums) : 0) + 1).padStart(pad, '0')}`;
          }
          if (!id.startsWith(pf) || !/^\d+$/.test(id.slice(pf.length))) throw new Error(`Mã bài ${setLabel(setKey)} dạng ${pf}${String(1).padStart(pad, '0')}…`);
          if (exList.some((e) => e.id === id)) throw new Error(`Bài ${id} đã có`);
          const fd = new FormData();
          fd.append('file', f.file.files[0]);
          await api(isP ? `/plugin/${id}/file` : isPp ? `/ppt/${id}/file` : isQz ? `/quiz/${id}/file` : `/excel/${id}/file`, { method: 'POST', body: fd });
          if (f.title.value.trim()) await api(`/exercises/${id}/meta`, json('PUT', { title: f.title.value.trim() }));
        }
        closeDialog();
        await loadEx();
        if (word) openEditor(id); else if (!isQz && !isP) setTimeout(loadEx, 6000);
      } catch (err) {
        $('#add-msg').className = 'msg error full';
        $('#add-msg').textContent = err.message;
        $('#add-ok').disabled = false;
      }
    };
  };

  // ---- Bài chấm theo kịch bản: yêu cầu, phần GV chấm, lệnh chấm ----
  async function pluginDialog(ex) {
    let d;
    try { d = await api(`/plugin/${ex}`); } catch (err) { alert(err.message); return; }
    const rows = (list) => `<ol class="req-list">${list.map((r) => `<li><span>${esc(r.description)}</span><b>${num(r.points)}</b></li>`).join('')}</ol>`;
    openDialog(`${ex} · ${d.title || ''}`, `${d.error ? `<div class="status error">${esc(d.error)}</div>` : ''}
      <p class="muted" style="margin-top:0">Nộp: <b>${esc(d.accept.join(', '))}</b>${d.accept.includes('.dwg') ? ` · ODA File Converter: ${d.oda ? 'đã cài' : '<b class="bad-text">chưa cài – chỉ nhận .dxf</b>'}` : ''}
        · lệnh chấm: <code>${esc(d.command.join(' '))}</code> (tối đa ${d.timeout_s} giây) · file: <code>${esc(d.file)}</code></p>
      ${d.description ? `<div class="plugin-desc">${esc(d.description).replace(/\n/g, '<br>')}</div>` : ''}
      ${d.requirements.length ? `<div class="sec-title">Máy chấm · ${num(d.max_score)} điểm</div>${rows(d.requirements)}` : ''}
      ${d.gv.length ? `<div class="sec-title">Giáo viên chấm tay · ${num(d.gv_points)} điểm (không tính vào điểm máy)</div>${rows(d.gv)}` : ''}`, '');
  }

  // ---- Đề trắc nghiệm: câu hỏi, đáp án, tỷ lệ trả lời đúng ----
  async function quizDialog(ex) {
    let d;
    try { d = await api(`/quiz/${ex}`); } catch (err) { alert(err.message); return; }
    const L = 'ABCDEFGH';
    const draw = d.draw ? (typeof d.draw === 'number' ? `rút ngẫu nhiên ${d.draw} câu` : `rút theo chương: ${Object.entries(d.draw).map(([c, n]) => `C${c}: ${n}`).join(', ')}`) : 'toàn bộ câu';
    openDialog(`${ex} · ${d.title}`, `<p class="muted" style="margin-top:0">${d.per_attempt} câu/lượt (${draw}) · ngân hàng ${d.total_bank} câu ·
        ${d.time_limit_min ? `${d.time_limit_min} phút` : 'không giới hạn thời gian'} · thang ${num(d.max_score)} ·
        ${d.attempts ? `tối đa ${d.attempts} lần` : 'làm nhiều lần'} · ${d.show_answers ? 'HV xem đáp án sau khi nộp' : 'HV chỉ xem điểm'}</p>
      <div class="table-wrap"><table class="data"><thead><tr><th>Mã</th><th>Câu hỏi · đáp án đúng</th><th class="num">Trả lời đúng</th></tr></thead>
      <tbody id="qz-rows"></tbody></table></div>`, '');
    $('#qz-rows').innerHTML = d.questions.map((x) => {
      const pct = x.stat.n ? Math.round(x.stat.ok * 100 / x.stat.n) : null;
      return `<tr><td class="mono">${esc(x.id)}${x.level ? `<div class="sub">${esc(x.level)}</div>` : ''}</td>
        <td>${esc(x.q)}<div class="sub">${x.options.map((o, k) => (k === x.answer ? `<b class="ok-text">${L[k]}. ${esc(o)}</b>` : `${L[k]}. ${esc(o)}`)).join(' · ')}</div></td>
        <td class="num">${pct === null ? '–' : `<b class="${pct < 40 ? 'bad-text' : pct >= 70 ? 'ok-text' : ''}">${pct}%</b><div class="sub">${x.stat.ok}/${x.stat.n}</div>`}</td></tr>`;
    }).join('');
  }

  // =====================================================================
  //  Lộ trình môn học: học liệu theo chương + bài chấm + mở/đóng cho học viên
  // =====================================================================
  const STEP = { bai_giang: ['book', 'Bài giảng'], thuc_hanh: ['edit', 'Thực hành'], btl: ['users', 'Bài tập lớn'], bai_tap: ['list', 'Bài tập'],
    on_tap: ['quiz', 'Ôn tập'], kiem_tra: ['check', 'Kiểm tra'], thi: ['alert', 'Thi'] };
  const lessonUrl = (f) => `/bai-giang/${f.split('/').map(encodeURIComponent).join('/')}`;
  const fbase = (f) => f.split('/').pop();
  let course = null;
  LOADERS.course = async () => {
    const [d, live] = await Promise.all([api('/course'), api('/quiz/in-progress').catch(() => [])]);
    course = d;
    const body = $('#cs-body');
    if (!d.has) {
      $('#cs-title').textContent = 'Lộ trình môn học';
      $('#cs-sub').textContent = '';
      body.innerHTML = `<div class="card"><b>Chưa có lộ trình.</b><p class="muted">Đặt tệp <span class="mono">khoa-hoc.json</span> vào thư mục học liệu
        (<span class="mono">${esc(d.dir)}</span>, biến môi trường LESSON_DIR). Bộ giáo án trung cấp sinh tệp này bằng
        <span class="mono">cong-cu/gen_cham_office.py</span>.</p></div>`;
      return;
    }
    $('#cs-title').textContent = d.ten;
    $('#cs-sub').textContent = [d.ma, d.tong_gio ? `${d.tong_gio} giờ` : '', d.don_vi].filter(Boolean).join(' · ');
    const flow = (d.quy_trinh || []).length ? `<ol class="flow">${d.quy_trinh.map((x) => `<li>${esc(x)}</li>`).join('')}</ol>` : '';
    const liveBox = live.length ? `<div class="card" style="margin-bottom:14px"><div class="card-head"><h2>${ic('clock')} Đang làm trắc nghiệm: ${live.length} học viên</h2>
        <button class="btn sm" data-goto="course">${ic('refresh')} Cập nhật</button></div>
        <div class="table-wrap"><table class="data"><tbody>${live.map((x) => `<tr><td><b>${esc(x.name)}</b><div class="sub">${esc(x.code)} · ${esc(x.class)}</div></td>
        <td>${esc(x.exercise)}</td><td class="num">${x.answered}/${x.total} câu</td>
        <td class="sub">${x.deadline ? `còn ${Math.max(0, Math.round((x.deadline - Date.now()) / 60000))} phút` : 'không giới hạn'}</td></tr>`).join('')}</tbody></table></div></div>` : '';
    body.innerHTML = flow + liveBox + d.chuong.map((c) => {
      const g = c.gio || {};
      const hours = [['lt', 'LT'], ['bt', 'BT'], ['th', 'TH'], ['btl', 'BTL'], ['kt', 'KT']].filter(([k]) => g[k]).map(([k, n]) => `${n} ${g[k]}`).join(' · ');
      return `<section class="chap${c.open ? '' : ' closed'}" data-so="${c.so}"><header><h2>${c.nhan ? esc(c.nhan) : `Chương ${esc(c.so)}.`} ${esc(c.ten)}</h2>
        ${hours ? `<span class="hours">${hours} giờ</span>` : ''}
        <label class="acc-row" style="margin:0;gap:8px" title="Học viên xem được học liệu chương này (phiếu, tệp mẫu, bài giảng)">
          <span class="lbl" style="font-size:12.5px">${c.open ? '<span class="on-txt">Đang mở cho HV</span>' : 'Đóng với HV'}</span>
          <span class="switch"><input type="checkbox" data-chap="${c.so}" ${c.open ? 'checked' : ''}><span></span></span></label></header>
        <ol class="steps">${c.buoc.map((b) => courseStep(b)).join('')}</ol></section>`;
    }).join('');
  };

  function courseStep(b) {
    const [icon, kname] = STEP[b.loai] || ['file', ''];
    const links = [];
    if (b.file) links.push(`<a class="btn sm" href="${lessonUrl(b.file)}" target="_blank" rel="noopener">${ic(b.loai === 'bai_giang' ? 'monitor' : 'file')} ${b.loai === 'bai_giang' ? 'Trình chiếu' : 'Phiếu'}</a>`);
    (b.tep || []).forEach((t) => links.push(`<a class="btn sm ghost" href="${lessonUrl(t)}" download>${ic('download')} ${esc(fbase(t))}</a>`));
    const gv = b.gv || {};
    const gvl = [gv.giao_an && `<a href="${lessonUrl(gv.giao_an)}">${ic('file')} Giáo án</a>`,
      ...(gv.dap_an || []).map((f) => `<a href="${lessonUrl(f)}" download>${ic('key')} ${esc(fbase(f))}</a>`),
      ...(gv.de || []).map((f) => `<a href="${lessonUrl(f)}" download>${ic('file')} ${esc(fbase(f))}</a>`)].filter(Boolean);
    const chips = (b.cham || []).map((x) => {
      if (x.missing || !x.exists) return `<span class="exl off" title="Chưa có bài ${esc(x.id)} trên hệ thống">${esc(x.id)} · chưa có</span>`;
      const st = x.students ? `${x.students} HV${x.avg10 != null ? ` · TB ${num(x.avg10)}` : ''}` : 'chưa nộp';
      return `<button class="exl" data-goto="m-${x.set}" title="${esc(x.set_label)} · ${x.set_open ? 'bộ đang mở' : 'bộ đang đóng (mở ở Cài đặt)'} · bấm xem bảng điểm">
        ${ic(x.type)} <b>${esc(x.id)}</b> <span class="gv">${st}</span>${x.set_open ? '<span class="acc-dot"></span>' : ''}</button>`;
    });
    return `<li class="step k-${esc(b.loai)}"><span class="si">${ic(icon)}</span>
      <div><div class="st">${b.ma ? `${esc(b.ma)} · ` : ''}${esc(b.ten)}<small>${esc(kname)}${b.thoi_luong ? ` · ${esc(b.thoi_luong)}` : ''}</small></div>
        ${b.mo_ta ? `<div class="sd">${esc(b.mo_ta)}</div>` : ''}
        ${links.length ? `<div class="links">${links.join('')}</div>` : ''}
        ${gvl.length || gv.ghi_chu ? `<div class="gv-box"><b>GV:</b> ${gvl.join('')}${gv.ghi_chu ? `<div>${esc(gv.ghi_chu)}</div>` : ''}</div>` : ''}</div>
      <div class="acts">${chips.join('')}</div></li>`;
  }

  $('#cs-body').addEventListener('change', async (e) => {
    const inp = e.target.closest('input[data-chap]');
    if (!inp || !course) return;
    const open = new Set(course.open);
    if (inp.checked) open.add(Number(inp.dataset.chap)); else open.delete(Number(inp.dataset.chap));
    try { await api('/course/chapters', json('PUT', { open: [...open] })); } catch (err) { alert(err.message); }
    LOADERS.course();
  });
  $$('[data-cs-all]').forEach((b) => {
    b.onclick = async () => {
      if (!course || !course.has) return;
      await api('/course/chapters', json('PUT', { open: b.dataset.csAll === 'on' ? course.chuong.map((c) => c.so) : [] }));
      LOADERS.course();
    };
  });

  // ---- Trình sửa tiêu chí Word ----
  let mode = 'form';
  const ce = new window.CriteriaEditor($('#ce-root'), { loadKeyLines: () => api(`/exercises/${editing}/key-lines`) });

  function editorMsg(html, cls) {
    const m = $('#editor-msg');
    m.className = `panel-msg ${cls || ''}`;
    m.innerHTML = html;
  }
  function setMode(m) {
    if (m === mode) return;
    if (m === 'form') {
      try { ce.load(JSON.parse($('#editor').value || '{}')); } catch (err) {
        editorMsg(`JSON lỗi: ${esc(err.message)}`, 'bad-text');
        return;
      }
    } else {
      $('#editor').value = ce.toText();
    }
    mode = m;
    $('#ce-root').hidden = m !== 'form';
    $('#editor').hidden = m !== 'json';
    $$('#mode-seg button').forEach((b) => b.classList.toggle('active', b.dataset.mode === m));
  }
  $$('#mode-seg button').forEach((b) => { b.onclick = () => setMode(b.dataset.mode); });
  const currentText = () => (mode === 'form' ? ce.toText() : $('#editor').value);
  function setText(text) {
    $('#editor').value = text;
    try { ce.load(JSON.parse(text)); } catch {
      setMode('json');
      editorMsg('Tiêu chí lỗi cú pháp JSON – sửa ở chế độ JSON.', 'bad-text');
    }
  }

  // cửa sổ sửa tiêu chí Word
  function closeEditor() { if ($('#dlg-crit').open) $('#dlg-crit').close(); }
  $('#dlg-crit').addEventListener('close', () => { editing = null; });
  // "Đổi ở Cài đặt" trong cửa sổ: đóng cửa sổ trước khi chuyển trang
  $('#dlg-crit').addEventListener('click', (e) => { if (e.target.closest('[data-goto]')) closeEditor(); }, true);

  async function openEditor(ex) {
    editing = ex;
    ce.keyLines = null;
    const [d, common] = await Promise.all([api(`/exercises/${ex}/criteria`), api('/word-grading')]);
    ce.common = common;
    if (!$('#dlg-crit').open) $('#dlg-crit').showModal();
    $('#editor-title').textContent = `Tiêu chí ${ex}`;
    editorMsg('');
    if (d.text) setText(d.text);
    else if (d.draft) { setText(d.draft); editorMsg('Bản nháp – chỉnh rồi Lưu.', 'muted'); }
    else { setText(JSON.stringify({ exercise: ex, title: '', max_score: 10, criteria: [] })); editorMsg('Chưa có tiêu chí – bấm "Sinh tự động".', 'muted'); }
  }
  $('#btn-close-editor').onclick = closeEditor;

  function showCheck(c) {
    if (!c) return '';
    if (c.problems && c.problems.length) return `<span class="bad-text">• ${c.problems.map(esc).join('\n• ')}</span>`;
    const r = c.self_check;
    if (!r) return '';
    const full = r.score === r.max_score;
    return `<span class="${full ? 'ok-text' : 'bad-text'}">Đáp án tự chấm: ${num(r.score)}/${num(r.max_score)} ${full ? '✔' : ''}</span>`
      + (r.errors.length ? `\n• ${r.errors.map(esc).join('\n• ')}` : '');
  }
  $('#btn-validate').onclick = async () => {
    editorMsg('Đang kiểm tra…', 'muted');
    try {
      const c = await api(`/exercises/${editing}/criteria/validate`, json('POST', { text: currentText() }));
      editorMsg(showCheck(c));
      if (mode === 'form') ce.setIssues(c);
    } catch (err) { editorMsg(esc(err.message), 'bad-text'); }
  };
  $('#btn-save').onclick = async () => {
    editorMsg('Đang lưu…', 'muted');
    try {
      const r = await api(`/exercises/${editing}/criteria`, json('PUT', { text: currentText() }));
      const d = await api(`/exercises/${editing}/criteria`);
      setText(d.text);
      if (mode === 'form' && r.check) ce.setIssues(r.check);
      editorMsg(`<span class="ok-text">Đã lưu.</span> ${showCheck(r.check)}`);
      loadEx();
    } catch (err) { editorMsg(esc(err.message), 'bad-text'); }
  };
  $('#btn-draft').onclick = async () => {
    if (!confirm('Thay nội dung đang soạn bằng tiêu chí sinh tự động từ đáp án? (chưa lưu)')) return;
    editorMsg('Đang sinh…', 'muted');
    try {
      const d = await api(`/exercises/${editing}/criteria/draft`, { method: 'POST' });
      setText(d.text);
      editorMsg('Đã sinh – tích các tiêu chí cùng yêu cầu rồi "Gộp đã chọn", chỉnh điểm, Lưu.', 'muted');
    } catch (err) { editorMsg(esc(err.message), 'bad-text'); }
  };
  $('#btn-regrade-all').onclick = async () => {
    if (!confirm(`Chấm lại mọi bài nộp ${editing} theo tiêu chí đã lưu?`)) return;
    try {
      const r = await api(`/exercises/${editing}/regrade-all`, { method: 'POST' });
      editorMsg(`<span class="ok-text">Đã xếp hàng ${r.count} bài.</span>`);
    } catch (err) { editorMsg(esc(err.message), 'bad-text'); }
  };
  $('#btn-help').onclick = async () => openDialog('Hướng dẫn tiêu chí', `<pre class="help">${esc(await api('/criteria-help'))}</pre>`);
  $('#editor').addEventListener('keydown', (e) => {
    if (e.key === 'Tab') { e.preventDefault(); e.target.setRangeText('  ', e.target.selectionStart, e.target.selectionEnd, 'end'); }
  });

  // ---- Bài Excel: tự kiểm tra & chỉnh điểm ----
  async function excelDialog(ex) {
    openDialog(`${ex} · Chấm & điểm`, '<div class="status"><span class="spinner"></span>Đang chấm sheet đáp án…</div>');
    let d;
    try { d = await api(`/excel/${ex}/selfcheck`, { method: 'POST' }); } catch (err) {
      $('#dlg-body').innerHTML = `<div class="status error">${esc(err.message)}</div>`;
      return;
    }
    const r = d.result;
    const ov = (d.overrides && d.overrides.groups) || {};
    const rows = [...r.criteria.map((c) => ({ ...c, skip: false })),
      ...(r.skipped || []).map((c) => ({ ...c, skip: true, weight: (ov[c.id] || {}).points ?? 1 }))];
    const full = r.score === r.max_score;
    openDialog(`${ex} · Chấm & điểm`, `
      <div class="toolbar">
        <span class="pill ${full ? 'ok' : 'bad'}">Đáp án tự chấm ${num(r.score)}/${num(r.max_score)} ${full ? '✔' : ''}</span>
        <span class="grow"></span>
        <label class="chk">Thang điểm <input type="number" id="xl-max" min="1" step="0.5" value="${esc((d.overrides || {}).max_score || 10)}" style="width:80px"></label>
      </div>
      <div class="table-wrap"><table class="data" id="xl-groups">
        <thead><tr><th>Vùng</th><th>Mô tả</th><th>Trọng số</th><th title="Bắt buộc dùng công thức">Công thức</th><th title="Để trống = công thức nào cũng được">Hàm bắt buộc</th><th>Bỏ qua</th></tr></thead>
        <tbody>${rows.map((c) => `<tr data-id="${esc(c.id)}">
          <td><b>${esc(c.id)}</b><div class="sub">${c.checked ? `${c.checked} ô` : ''}${c.key_functions && c.key_functions.length ? ' · ' + esc(c.key_functions.join(', ')) : ''}</div></td>
          <td><input class="g-desc" value="${esc(c.description)}" style="width:100%"></td>
          <td><input class="g-w" type="number" min="0" step="0.5" value="${esc(c.weight ?? 1)}" style="width:70px"></td>
          <td style="text-align:center"><input class="g-f" type="checkbox" ${c.require_formula ? 'checked' : ''}></td>
          <td><input class="g-fn" value="${esc((c.functions || []).join(', '))}" placeholder="VLOOKUP…" style="width:120px"></td>
          <td style="text-align:center"><input class="g-skip" type="checkbox" ${c.skip ? 'checked' : ''}></td>
        </tr>`).join('')}</tbody></table></div>
      <span class="msg" id="xl-msg"></span>`,
    `<a class="btn" href="/api/exercises/${ex}/download">${ic('download')} File đề SV</a><span style="flex:1"></span>
     <button class="btn" id="xl-reset">Mặc định</button><button class="btn primary" id="xl-save">Lưu</button>`);
    const defaults = Object.fromEntries(r.criteria.map((c) => [c.id, c]));
    const save = async (reset) => {
      const groups = {};
      if (!reset) {
        $$('#xl-groups tbody tr').forEach((tr) => {
          const id = tr.dataset.id;
          const g = {};
          const def = defaults[id] || {};
          const desc = tr.querySelector('.g-desc').value.trim();
          if (desc && desc !== def.description) g.description = desc;
          const w = Number(tr.querySelector('.g-w').value);
          if (!Number.isNaN(w) && w !== def.weight) g.points = w;
          const f = tr.querySelector('.g-f').checked;
          if (f !== def.require_formula) g.require_formula = f;
          const fn = tr.querySelector('.g-fn').value.split(/[,\s]+/).filter(Boolean);
          if (fn.length) g.functions = fn;
          if (tr.querySelector('.g-skip').checked) { g.skip = true; if (!g.description) g.description = desc; }
          if (Object.keys(g).length) groups[id] = g;
        });
      }
      await api(`/excel/${ex}/overrides`, json('PUT', { max_score: reset ? 10 : Number($('#xl-max').value) || 10, groups }));
      $('#xl-msg').className = 'msg ok-text';
      $('#xl-msg').textContent = 'Đã lưu.';
      loadEx();
      if (reset) excelDialog(ex);
    };
    $('#xl-save').onclick = () => save(false).catch((err) => { $('#xl-msg').className = 'msg error'; $('#xl-msg').textContent = err.message; });
    $('#xl-reset').onclick = () => { if (confirm('Bỏ mọi tùy chỉnh?')) save(true); };
  }

  // ---- Bài PowerPoint: tự kiểm tra & chỉnh điểm ----
  async function pptDialog(ex) {
    openDialog(`${ex} · Chấm & điểm`, '<div class="status"><span class="spinner"></span>Đang chấm bản mẫu…</div>');
    let d;
    try { d = await api(`/ppt/${ex}/selfcheck`, { method: 'POST' }); } catch (err) {
      $('#dlg-body').innerHTML = `<div class="status error">${esc(err.message)}</div>`;
      return;
    }
    const r = d.result;
    const ov = (d.overrides && d.overrides.groups) || {};
    const rows = [...r.criteria.map((c) => ({ ...c, skip: false })),
      ...(r.skipped || []).map((c) => ({ ...c, skip: true, weight: (ov[c.id] || {}).points ?? 1 }))];
    const full = r.score === r.max_score;
    openDialog(`${ex} · Chấm & điểm`, `
      <div class="toolbar">
        <span class="pill ${full ? 'ok' : 'bad'}">Bản mẫu tự chấm ${num(r.score)}/${num(r.max_score)} ${full ? '✔' : ''}</span>
        <span class="grow"></span>
        <label class="chk">Thang điểm <input type="number" id="pp-max" min="1" step="0.5" value="${esc((d.overrides || {}).max_score || 10)}" style="width:80px"></label>
      </div>
      <div class="table-wrap"><table class="data" id="pp-groups">
        <thead><tr><th>Nhóm</th><th>Mô tả</th><th>Trọng số</th><th>Bỏ qua</th></tr></thead>
        <tbody>${rows.map((c) => `<tr data-id="${esc(c.id)}">
          <td><b>${esc(c.id)}</b>${c.hard ? '<div><span class="pill queued">Bắt buộc</span></div>' : ''}
            <div class="sub">${c.checked ? `${c.checked} mục` : ''}</div></td>
          <td><input class="g-desc" value="${esc(c.description)}" style="width:100%"></td>
          <td><input class="g-w" type="number" min="0" step="0.5" value="${esc(c.weight ?? 1)}" style="width:70px"></td>
          <td style="text-align:center"><input class="g-skip" type="checkbox" ${c.skip ? 'checked' : ''}
            ${c.hard ? 'disabled title="Tiêu chí bắt buộc cho mọi bài PowerPoint, không bỏ qua được"' : ''}></td>
        </tr>`).join('')}</tbody></table></div>
      ${rows.some((c) => c.id === 'transition') ? `<label class="chk" style="margin-top:10px"><input type="checkbox" id="pp-exact" ${(ov.transition || {}).exact ? 'checked' : ''}>
        Hiệu ứng chuyển slide phải giống mẫu (mặc định: chỉ cần có)</label>` : ''}
      <span class="msg" id="pp-msg"></span>`,
    `<a class="btn" href="/api/exercises/${ex}/media">${ic('image')} Ảnh trong bài</a><span style="flex:1"></span>
     <button class="btn" id="pp-reset">Mặc định</button><button class="btn primary" id="pp-save">Lưu</button>`);
    const defaults = Object.fromEntries(r.criteria.map((c) => [c.id, c]));
    const save = async (reset) => {
      const groups = {};
      if (!reset) {
        $$('#pp-groups tbody tr').forEach((tr) => {
          const id = tr.dataset.id;
          const g = {};
          const def = defaults[id] || {};
          const desc = tr.querySelector('.g-desc').value.trim();
          if (desc && desc !== def.description) g.description = desc;
          const w = Number(tr.querySelector('.g-w').value);
          if (!Number.isNaN(w) && w !== def.weight) g.points = w;
          if (tr.querySelector('.g-skip').checked) g.skip = true;
          if (Object.keys(g).length) groups[id] = g;
        });
        if ($('#pp-exact') && $('#pp-exact').checked) groups.transition = { ...(groups.transition || {}), exact: true };
      }
      await api(`/ppt/${ex}/overrides`, json('PUT', { max_score: reset ? 10 : Number($('#pp-max').value) || 10, groups }));
      $('#pp-msg').className = 'msg ok-text';
      $('#pp-msg').textContent = 'Đã lưu.';
      loadEx();
      if (reset) pptDialog(ex);
    };
    $('#pp-save').onclick = () => save(false).catch((err) => { $('#pp-msg').className = 'msg error'; $('#pp-msg').textContent = err.message; });
    $('#pp-reset').onclick = () => { if (confirm('Bỏ mọi tùy chỉnh?')) save(true); };
  }

  // =====================================================================
  //  Sinh viên
  // =====================================================================
  let stList = [];
  const stSel = new Set();
  LOADERS.students = () => loadStudents(true);

  async function loadStudents(withClasses) {
    if (withClasses) {
      const cls = await api('/students/classes');
      const cur = $('#st-class').value;
      $('#st-class').innerHTML = `<option value="">Mọi lớp</option>${cls.map((c) => `<option value="${esc(c.c)}">${esc(c.c || '(chưa có lớp)')} · ${c.n}</option>`).join('')}`;
      $('#st-class').value = cur;
    }
    const p = new URLSearchParams();
    if ($('#st-class').value) p.set('class', $('#st-class').value);
    if ($('#st-q').value.trim()) p.set('q', $('#st-q').value.trim());
    stList = await api(`/students?${p}`);
    [...stSel].forEach((id) => { if (!stList.some((s) => s.id === id)) stSel.delete(id); });
    $('#st-rows').innerHTML = stList.map((s) => `<tr data-id="${s.id}">
      <td><input type="checkbox" class="st-cb" ${stSel.has(s.id) ? 'checked' : ''}></td>
      <td class="mono"><b>${esc(s.username)}</b></td><td>${esc(s.full_name)}</td><td>${esc(s.class_name)}</td>
      <td class="num">${s.submissions || 0}</td><td class="num">${s.avg != null ? num(s.avg) : '–'}</td>
      <td class="sub">${dt(s.last_login)}</td>
      <td>${s.active ? '<span class="pill ok">Hoạt động</span>' : '<span class="pill off">Khóa</span>'}</td>
      <td class="actions">
        <button class="btn ghost icon" data-act="edit" title="Sửa">${ic('edit')}</button>
        <button class="btn ghost icon" data-act="reset" title="Đặt lại mật khẩu">${ic('key')}</button>
        <button class="btn ghost icon" data-act="toggle" title="${s.active ? 'Khóa' : 'Mở khóa'}">${ic(s.active ? 'lock' : 'unlock')}</button>
        <button class="btn ghost icon danger" data-act="del" title="Xóa">${ic('trash')}</button>
      </td></tr>`).join('') || '<tr><td colspan="9" class="empty">Chưa có tài khoản. Bấm "Thêm sinh viên" hoặc "Nhập danh sách".</td></tr>';
    updateSel();
  }

  function updateSel() {
    $('#st-sel').textContent = stSel.size ? `Đã chọn ${stSel.size}` : '';
    $$('[data-bulk]').forEach((b) => { b.disabled = !stSel.size; });
    $('#st-all').checked = !!stList.length && stList.every((s) => stSel.has(s.id));
  }

  let stTimer;
  $('#st-q').addEventListener('input', () => { clearTimeout(stTimer); stTimer = setTimeout(() => loadStudents(), 300); });
  $('#st-class').addEventListener('change', () => loadStudents());
  $('#st-all').addEventListener('change', (e) => {
    stList.forEach((s) => (e.target.checked ? stSel.add(s.id) : stSel.delete(s.id)));
    $$('.st-cb').forEach((c) => { c.checked = e.target.checked; });
    updateSel();
  });

  function passwordsDialog(title, list, note) {
    openDialog(title, `${note ? `<p class="muted" style="margin-top:0">${note}</p>` : ''}
      <div class="table-wrap"><table class="data"><thead><tr><th>Tài khoản</th><th>Họ tên</th><th>Lớp</th><th>Mật khẩu</th></tr></thead>
      <tbody>${list.map((x) => `<tr><td class="mono">${esc(x.username)}</td><td>${esc(x.full_name || '')}</td><td>${esc(x.class_name || '')}</td>
        <td class="mono"><b>${esc(x.password)}</b></td></tr>`).join('')}</tbody></table></div>`,
    `<button class="btn primary" id="dl-pw">${ic('download')} Tải danh sách (CSV)</button>`);
    $('#dl-pw').onclick = () => downloadCsv('tai-khoan-sinh-vien.csv',
      [['Tài khoản', 'Họ tên', 'Lớp', 'Mật khẩu'], ...list.map((x) => [x.username, x.full_name, x.class_name, x.password])]);
  }

  $('#st-rows').addEventListener('change', (e) => {
    if (!e.target.classList.contains('st-cb')) return;
    const id = Number(e.target.closest('tr').dataset.id);
    if (e.target.checked) stSel.add(id); else stSel.delete(id);
    updateSel();
  });

  $('#st-rows').addEventListener('click', async (e) => {
    const b = e.target.closest('button[data-act]');
    if (!b) return;
    const id = Number(b.closest('tr').dataset.id);
    const s = stList.find((x) => x.id === id);
    try {
      if (b.dataset.act === 'edit') return studentForm(s);
      if (b.dataset.act === 'reset') {
        if (!confirm(`Đặt lại mật khẩu cho ${s.username}?`)) return;
        const r = await api(`/students/${id}/reset`, { method: 'POST' });
        return passwordsDialog('Mật khẩu mới', [{ ...s, password: r.password }]);
      }
      if (b.dataset.act === 'toggle') await api(`/students/${id}`, json('PUT', { active: !s.active }));
      if (b.dataset.act === 'del') {
        if (!confirm(`Xóa tài khoản ${s.username}? Bài đã nộp vẫn giữ.`)) return;
        await api(`/students/${id}`, { method: 'DELETE' });
      }
      loadStudents(true);
    } catch (err) { alert(err.message); }
  });

  $$('[data-bulk]').forEach((b) => {
    b.onclick = async () => {
      const act = b.dataset.bulk;
      const label = { lock: 'Khóa', unlock: 'Mở khóa', reset: 'Đặt lại mật khẩu', delete: 'Xóa' }[act];
      if (!confirm(`${label} ${stSel.size} tài khoản?`)) return;
      try {
        const r = await api('/students/bulk', json('POST', { ids: [...stSel], action: act }));
        if (act === 'delete') stSel.clear();
        await loadStudents(true);
        if (act === 'reset') passwordsDialog('Mật khẩu mới', r.passwords, 'Lưu hoặc in danh sách để phát cho sinh viên.');
      } catch (err) { alert(err.message); }
    };
  });

  function studentForm(s) {
    const isNew = !s;
    openDialog(isNew ? 'Thêm sinh viên' : `Sửa ${s.username}`, `
      <form id="st-form" class="form-grid">
        <label>Tài khoản (mã SV)<input name="username" value="${esc(s ? s.username : '')}" ${isNew ? '' : 'disabled'}></label>
        <label>Lớp<input name="class_name" value="${esc(s ? s.class_name : $('#st-class').value)}"></label>
        <label class="full">Họ tên<input name="full_name" value="${esc(s ? s.full_name : '')}"></label>
        ${isNew ? '<label class="full">Mật khẩu<input name="password" placeholder="Để trống = tự sinh"></label>' : ''}
        <span class="msg error full" id="st-msg"></span>
      </form>`, `<button class="btn primary" id="st-ok">${ic('check')} Lưu</button>`);
    $('#st-ok').onclick = async () => {
      const f = $('#st-form');
      try {
        if (isNew) {
          const r = await api('/students', json('POST', { username: f.username.value.trim(), full_name: f.full_name.value.trim(),
            class_name: f.class_name.value.trim(), password: f.password.value.trim() }));
          await loadStudents(true);
          passwordsDialog('Đã tạo tài khoản', [{ ...r.student, password: r.password }]);
        } else {
          await api(`/students/${s.id}`, json('PUT', { full_name: f.full_name.value.trim(), class_name: f.class_name.value.trim() }));
          closeDialog();
          loadStudents(true);
        }
      } catch (err) { $('#st-msg').textContent = err.message; }
    };
  }
  $('#btn-add-st').onclick = () => studentForm(null);

  $('#btn-import').onclick = () => {
    openDialog('Nhập danh sách sinh viên', `
      <p class="muted" style="margin-top:0">Mỗi dòng: <b>tài khoản</b> · <b>họ tên</b> · <b>lớp</b> · <b>mật khẩu</b> (tùy chọn).
        Dán từ Excel hoặc ngăn cách bằng dấu phẩy. Bỏ trống mật khẩu = tự sinh.</p>
      <textarea id="imp-text" class="code" style="min-height:220px" placeholder="SV001&#9;Nguyễn Văn A&#9;CNTT1&#10;SV002&#9;Trần Thị B&#9;CNTT1"></textarea>
      <div class="toolbar" style="margin:10px 0 0">
        <label class="chk">Lớp mặc định <input id="imp-class" style="width:140px"></label>
        <label class="chk">File .csv/.txt <input type="file" id="imp-file" accept=".csv,.txt"></label>
      </div>
      <span class="msg error" id="imp-msg"></span>`, `<button class="btn primary" id="imp-ok">${ic('check')} Nhập</button>`);
    $('#imp-file').onchange = async (e) => { const f = e.target.files[0]; if (f) $('#imp-text').value = await f.text(); };
    $('#imp-ok').onclick = async () => {
      try {
        const r = await api('/students/import', json('POST', { text: $('#imp-text').value, class_name: $('#imp-class').value.trim() }));
        await loadStudents(true);
        const note = `Tạo mới ${r.created.length} · cập nhật ${r.updated}${r.errors.length ? ` · lỗi ${r.errors.length}:<br>${r.errors.map(esc).join('<br>')}` : ''}`;
        if (r.created.length) passwordsDialog('Kết quả nhập', r.created, note);
        else openDialog('Kết quả nhập', `<p>${note}</p>`);
      } catch (err) { $('#imp-msg').textContent = err.message; }
    };
  };

  // =====================================================================
  //  Hệ thống
  // =====================================================================
  function renderAccess(list) {
    const by = Object.fromEntries(list.map((x) => [x.key, x]));
    const nOpen = list.filter((x) => x.open).length;
    setTabStatus('access', `${nOpen}/${list.length} phần đang mở`, nOpen > 0);
    $('#acc-grid').innerHTML = TYPES.map(([t, tn]) => `<div class="acc-col"><h3>${ic(t)} ${tn}</h3>
      ${KINDS.map(([k]) => {
        const kn = kindName(t, k);
        const x = by[`${t}-${k}`];
        return `<label class="acc-row"><span class="lbl">${kn}<small>${x.count} bài · ${x.open ? '<span class="on-txt">đang mở</span>' : 'đang đóng'}</small></span>
          <span class="switch"><input type="checkbox" data-acc="${x.key}" ${x.open ? 'checked' : ''}><span></span></span></label>`;
      }).join('')}</div>`).join('');
  }
  // ---------------- Tab của trang Cài đặt ----------------
  $$('#set-tabs .set-ic, #pg-system .set-head .set-ic').forEach((el) => { el.outerHTML = `<span class="set-ic">${ic(el.dataset.ic)}</span>`; });
  function setTab(tab) {
    if (!$(`#pg-system [data-panel="${tab}"]`)) tab = 'access';
    $$('#set-tabs button').forEach((b) => b.classList.toggle('active', b.dataset.tab === tab));
    $$('#pg-system .set-panel').forEach((p) => { p.hidden = p.dataset.panel !== tab; });
    try { sessionStorage.setItem('setTab', tab); } catch { /* */ }
  }
  $('#set-tabs').addEventListener('click', (e) => { const b = e.target.closest('button[data-tab]'); if (b) setTab(b.dataset.tab); });
  function setTabStatus(tab, text, on) {
    const el = $(`#set-tabs [data-st="${tab}"]`);
    if (!el) return;
    el.textContent = text;
    el.classList.toggle('on', !!on);
  }

  async function saveAccess(patch) {
    const m = $('#acc-msg');
    m.className = 'msg muted';
    m.textContent = 'Đang lưu…';
    try {
      await api('/access', json('PUT', patch));
      renderAccess(await refreshAccess());
      m.className = 'msg ok-text';
      m.textContent = 'Đã lưu';
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; renderAccess(await refreshAccess()); }
  }
  $('#acc-grid').addEventListener('change', (e) => {
    const cb = e.target.closest('[data-acc]');
    if (cb) saveAccess({ [cb.dataset.acc]: cb.checked });
  });
  $$('[data-acc-all]').forEach((b) => {
    b.onclick = () => {
      const mode = b.dataset.accAll;
      if (mode === 'none' && !confirm('Đóng mọi phần bài? Sinh viên sẽ không làm được bài nào.')) return;
      saveAccess(Object.fromEntries(SET_KEYS.map((k) => [k, mode === 'th' && k.endsWith('-th')])));
    };
  });

  async function loadOptions() {
    const o = await api('/options');
    $('#opt-excel-dl').checked = o.excel_download;
    $('#opt-lessons').checked = o.lessons_open;
  }
  // ---------------- Bài giảng ----------------
  $('#ls-open').innerHTML = `${ic('book')} Mở bài giảng`;
  $('#ls-edit').innerHTML = `${ic('edit')} Sửa bài giảng`;
  async function loadLessons() {
    const d = await api('/lessons');
    $('#ls-rows').innerHTML = d.lessons.map((l) => `<tr><td title="${esc(l.file)}">${esc((l.title || l.file).replace(/^Chuyên đề\s*/i, ''))}</td>
      <td class="actions"><a class="btn ghost icon" href="/bai-giang/${encodeURI(l.file)}" target="_blank" rel="noopener" title="Xem">${ic('eye')}</a></td></tr>`).join('')
      || '<tr><td colspan="2" class="empty">Không tìm thấy bài giảng</td></tr>';
    setTabStatus('lessons', `${d.lessons.length} bài · ${d.open ? 'đang mở' : 'đang đóng'}`, d.open);
  }
  $('#opt-lessons').addEventListener('change', async (e) => {
    const m = $('#ls-msg');
    try {
      await api('/options', json('PUT', { lessons_open: e.target.checked }));
      m.className = 'msg ok-text';
      m.textContent = e.target.checked ? 'Đã mở' : 'Đã đóng';
      loadLessons().catch(() => {});
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; loadOptions(); }
  });
  $('#opt-excel-dl').addEventListener('change', async (e) => {
    const m = $('#acc-msg');
    try {
      await api('/options', json('PUT', { excel_download: e.target.checked }));
      m.className = 'msg ok-text';
      m.textContent = e.target.checked ? 'Đã cho phép tải file đề Excel' : 'Đã tắt tải file đề Excel';
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; loadOptions(); }
  });

  // ---------------- Phát đề kiểm tra / thi KTHP ----------------
  let asgMode = 'random';
  function asgMsg(text, bad) {
    const m = $('#asg-msg');
    m.className = `msg ${bad ? 'error' : 'ok-text'}`;
    m.textContent = text || '';
  }
  async function loadAssign(withClasses) {
    if (withClasses) {
      const cls = await api('/students/classes');
      const cur = $('#asg-class').value;
      $('#asg-class').innerHTML = `<option value="">Tất cả sinh viên</option>${cls.filter((c) => c.c)
        .map((c) => `<option value="${esc(c.c)}">Lớp ${esc(c.c)} (${c.n} SV)</option>`).join('')}`;
      $('#asg-class').value = cur;
    }
    const d = await api(`/assign?class=${encodeURIComponent($('#asg-class').value)}`);
    asgMode = d.mode;
    const given = d.sets.reduce((a, x) => a + x.assigned, 0);
    setTabStatus('assign', `${asgMode === 'random' ? 'Ngẫu nhiên' : 'Tuần tự'} · ${given ? `đã phát ${given}` : 'chưa phát'}`, given > 0);
    $$('#asg-mode button').forEach((b) => b.classList.toggle('active', b.dataset.mode === asgMode));
    $('#asg-rows').innerHTML = d.sets.map((s) => {
      const full = s.students && s.assigned === s.students;
      return `<tr data-set="${s.key}">
        <td>${ic(s.type)} <b>${esc(s.label)}</b></td>
        <td class="num">${s.exercises}</td>
        <td class="num"><span class="pill ${full ? 'ok' : s.assigned ? 'queued' : 'off'}">${s.assigned}/${s.students}</span></td>
        <td class="num">${s.assigned ? s.max_per_exercise : '–'}</td>
        <td>${s.open ? '<span class="pill ok">Đang mở</span>' : '<span class="pill off">Đang đóng</span>'}</td>
        <td class="actions">
          <button class="btn sm primary" data-asg="give" ${full ? 'disabled title="Mọi sinh viên đã có đề"' : 'title="Phát cho sinh viên chưa có đề"'}>${ic('send')} Phát đề</button>
          <button class="btn sm" data-asg="redo" title="Thu hồi rồi phát lại toàn bộ" ${s.assigned ? '' : 'disabled'}>${ic('refresh')} Phát lại</button>
          <button class="btn ghost icon" data-asg="list" title="Danh sách sinh viên – đề">${ic('list')}</button>
          <button class="btn ghost icon danger" data-asg="clear" title="Thu hồi đề" ${s.assigned ? '' : 'disabled'}>${ic('trash')}</button>
        </td></tr>`;
    }).join('');
  }
  $$('#asg-mode button').forEach((b) => {
    b.onclick = async () => {
      try {
        await api('/options', json('PUT', { assign_mode: b.dataset.mode }));
        asgMsg(`Cách phát: ${b.dataset.mode === 'random' ? 'ngẫu nhiên' : 'tuần tự'}`);
        loadAssign();
      } catch (err) { asgMsg(err.message, true); }
    };
  });
  $('#asg-class').addEventListener('change', () => loadAssign());
  $('#asg-rows').addEventListener('click', async (e) => {
    const b = e.target.closest('[data-asg]');
    if (!b) return;
    const key = b.closest('tr').dataset.set;
    const cls = $('#asg-class').value;
    const scope = cls ? `lớp ${cls}` : 'tất cả sinh viên';
    const how = asgMode === 'random' ? 'ngẫu nhiên' : 'tuần tự';
    try {
      if (b.dataset.asg === 'give') {
        const r = await api(`/assign/${key}`, json('POST', { class: cls }));
        asgMsg(`${setLabel(key)}: đã phát ${r.assigned} đề (${how}) · ${r.exercises} đề cho ${r.students} SV · tối đa ${r.max_per_exercise} SV/đề`);
      } else if (b.dataset.asg === 'redo') {
        if (!confirm(`Phát lại ${setLabel(key)} (${how}) cho ${scope}?\nĐề cũ bị thu hồi; bài sinh viên đã nộp vẫn giữ trong bảng điểm.`)) return;
        const r = await api(`/assign/${key}`, json('POST', { class: cls, redo: true }));
        asgMsg(`${setLabel(key)}: đã phát lại ${r.assigned} đề · tối đa ${r.max_per_exercise} SV/đề`);
      } else if (b.dataset.asg === 'clear') {
        if (!confirm(`Thu hồi đề ${setLabel(key)} của ${scope}? Sinh viên sẽ không còn thấy đề.`)) return;
        await api(`/assign/${key}?class=${encodeURIComponent(cls)}`, { method: 'DELETE' });
        asgMsg(`${setLabel(key)}: đã thu hồi đề`);
      } else if (b.dataset.asg === 'list') {
        return assignList(key);
      }
      loadAssign();
    } catch (err) { asgMsg(err.message, true); }
  });

  async function assignList(key) {
    const cls = $('#asg-class').value;
    const d = await api(`/assign/${key}?class=${encodeURIComponent(cls)}`);
    const opts = (cur) => `<option value="">– chưa phát –</option>${d.pool.map((x) => `<option${x === cur ? ' selected' : ''}>${x}</option>`).join('')}`;
    openDialog(`${setLabel(key)} · ${cls ? `Lớp ${cls}` : 'Tất cả sinh viên'}`, `
      <p class="muted" style="margin-top:0">${d.rows.filter((r) => r.exercise).length}/${d.rows.length} sinh viên đã có đề.
        Đổi đề ở cột <b>Đề</b> (lưu ngay).</p>
      <div class="table-wrap"><table class="data" id="asg-list">
        <thead><tr><th>#</th><th>Mã SV</th><th>Họ tên</th><th>Lớp</th><th>Đề</th><th class="num">Lần nộp</th><th>Phát lúc</th></tr></thead>
        <tbody>${d.rows.map((r, i) => `<tr data-sid="${r.id}"><td class="sub">${i + 1}</td><td class="mono">${esc(r.username)}</td>
          <td>${esc(r.full_name)}</td><td>${esc(r.class_name)}</td>
          <td><select class="asg-ex">${opts(r.exercise)}</select></td>
          <td class="num">${r.submissions || ''}</td>
          <td class="sub">${r.assigned_at ? dt(r.assigned_at) : ''}${r.mode === 'manual' ? ' · sửa tay' : ''}</td></tr>`).join('')
        || '<tr><td colspan="7" class="empty">Chưa có tài khoản sinh viên</td></tr>'}</tbody></table></div>
      <span class="msg" id="asgl-msg"></span>`,
    `<button class="btn" id="asg-csv">${ic('download')} Tải danh sách (CSV)</button>`);
    $('#asg-list').addEventListener('change', async (e) => {
      const sel = e.target.closest('.asg-ex');
      if (!sel) return;
      const tr = sel.closest('tr');
      const m = $('#asgl-msg');
      try {
        await api(`/assign/${key}/${tr.dataset.sid}`, json('PUT', { exercise: sel.value }));
        m.className = 'msg ok-text';
        m.textContent = `Đã lưu: ${tr.children[1].textContent} → ${sel.value || 'chưa phát'}`;
        loadAssign();
      } catch (err) { m.className = 'msg error'; m.textContent = err.message; }
    });
    $('#asg-csv').onclick = () => downloadCsv(`phat-de-${key}${cls ? '-' + cls : ''}.csv`,
      [['Mã SV', 'Họ tên', 'Lớp', 'Đề'], ...d.rows.map((r) => [r.username, r.full_name, r.class_name, r.exercise || ''])]);
  }

  async function loadWordGrading() {
    const w = await api('/word-grading');
    const f = $('#wg-form');
    ['max_score', 'match_threshold', 'size', 'length_cm', 'tab_cm'].forEach((k) => { f[k].value = w[k]; });
    setTabStatus('word', `Thang ${String(w.max_score).replace('.', ',')} · ghép ${w.match_threshold}%`, true);
    return w;
  }
  async function saveWordGrading(body) {
    const m = $('#wg-msg');
    try {
      await api('/word-grading', json('PUT', body));
      await loadWordGrading();
      m.className = 'msg ok-text';
      m.textContent = 'Đã lưu';
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; }
  }
  $('#wg-save').onclick = () => {
    const f = $('#wg-form');
    saveWordGrading(Object.fromEntries(['max_score', 'match_threshold', 'size', 'length_cm', 'tab_cm'].map((k) => [k, f[k].value])));
  };
  $('#wg-reset').onclick = () => saveWordGrading({ max_score: 10, match_threshold: 60, size: 0.5, length_cm: 0.1, tab_cm: 0.1 });
  $('#wg-form').addEventListener('submit', (e) => { e.preventDefault(); $('#wg-save').click(); });

  LOADERS.system = async () => {
    let tab = 'access';
    try { tab = sessionStorage.getItem('setTab') || tab; } catch { /* */ }
    setTab(tab);
    renderAccess(await refreshAccess());
    loadWordGrading().catch(() => {});
    loadLessons().catch(() => {});
    loadOptions().catch(() => {});
    loadAssign(true).catch((err) => asgMsg(err.message, true));
    const r = await (await fetch('/api/status')).json();
    const g = r.grader;
    setTabStatus('system', g ? `Đang chạy · ${g.workers.length} worker` : 'Chưa chạy', !!g);
    $('#sys-status').innerHTML = `<p style="margin-top:0">Hàng đợi: <b>${r.queue.waiting}</b> chờ · <b>${r.queue.grading}</b> đang chấm</p>`
      + (g ? `<div class="table-wrap"><table class="data"><thead><tr><th>Worker</th><th>Word PID</th><th>Excel PID</th><th>PPT PID</th><th>Trạng thái</th><th class="num">Đã chấm</th><th class="num">Khởi động lại</th></tr></thead><tbody>
        ${g.workers.map((w) => `<tr><td>#${w.id}</td><td class="mono">${w.word_pid || '–'}</td><td class="mono">${w.excel_pid || '–'}</td><td class="mono">${w.ppt_pid || '–'}</td>
          <td>${w.busy ? '<span class="pill queued">Đang chấm</span>' : '<span class="pill ok">Rảnh</span>'}</td>
          <td class="num">${w.done}</td><td class="num">${w.restarts}</td></tr>`).join('')}</tbody></table></div>`
        : '<div class="status error">Dịch vụ chấm chưa chạy – xem data\\logs\\server.log</div>');
  };
  $('#pw-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const m = $('#pw-msg');
    try {
      await api('/password', json('POST', { old_password: $('#pw-old').value, new_password: $('#pw-new').value }));
      m.className = 'msg ok-text';
      m.textContent = 'Đã đổi';
      $('#pw-form').reset();
      $('#must-change').hidden = true;
    } catch (err) { m.className = 'msg error'; m.textContent = err.message; }
  });

  // =====================================================================
  //  Chiếu màn hình
  // =====================================================================
  $('#sc-preview').innerHTML = `${ic('eye')} Xem thử`;
  $('#sc-start').innerHTML = `${ic('play')} Bắt đầu chiếu`;
  $('#sc-stop').innerHTML = `${ic('stop')} Dừng chiếu`;
  $('#sc-apply').innerHTML = `${ic('refresh')} Áp dụng cấu hình`;
  $('#qa-btn').innerHTML = `${ic('hand')}<span>Hỏi đáp</span><span class="badge" hidden>0</span>`;

  let scTimer;
  let scBusy = false;
  let scRunning = false;
  const onScreenPage = () => location.hash === '#screen';
  const scForm = () => ({ monitor: $('#sc-monitor').value, fps: $('#sc-fps').value,
    quality: $('#sc-quality').value, max_width: $('#sc-width').value });
  const setSel = (el, v) => {
    if (![...el.options].some((o) => o.value === String(v))) el.add(new Option(String(v), String(v)));
    el.value = String(v);
  };
  function scMsg(text, bad) {
    const m = $('#sc-msg');
    m.textContent = text || '';
    m.className = `panel-msg${text ? (bad ? ' status error' : ' status') : ''}`;
  }

  function copyText(text) {
    // Trên http (không phải localhost) trình duyệt không cho dùng navigator.clipboard.
    if (navigator.clipboard && window.isSecureContext) return navigator.clipboard.writeText(text);
    const box = document.createElement('textarea');
    box.value = text;
    document.body.appendChild(box);
    box.select();
    document.execCommand('copy');
    box.remove();
    return Promise.resolve();
  }

  async function refreshScreen(first) {
    clearTimeout(scTimer);
    if (!onScreenPage()) return;
    try {
      const s = await api('/screen');
      scRunning = s.running;
      const pill = $('#sc-live');
      pill.className = `pill ${s.live ? 'ok' : s.running ? 'queued' : 'off'}`;
      pill.textContent = s.live ? '● Đang chiếu' : s.running ? 'Đang khởi động…' : 'Chưa chiếu';
      if (first || !$('#sc-monitor').options.length) {
        const mons = s.monitors.length ? s.monitors : [{ index: s.config.monitor, width: 0, height: 0 }];
        $('#sc-monitor').innerHTML = mons.map((m) => `<option value="${m.index}">Màn hình ${m.index}`
          + `${m.width ? `: ${m.width}×${m.height}` : ''}${m.primary ? ' (chính)' : ''}</option>`).join('');
        setSel($('#sc-monitor'), s.monitor || s.config.monitor);
        setSel($('#sc-fps'), s.config.fps);
        setSel($('#sc-quality'), s.config.quality);
        setSel($('#sc-width'), s.config.max_width);
      }
      if (!scBusy) {
        $('#sc-start').disabled = s.running;
        $('#sc-stop').disabled = !s.running;
        $('#sc-apply').disabled = !s.running;
      }
      $('#sc-stats').textContent = s.live
        ? `${s.viewers} người xem · ${s.fps} fps · ${(s.kbps / 1000).toFixed(1)} Mbit/s${s.size ? ` · ${s.size[0]}×${s.size[1]}` : ''}`
        : '';
      if (s.error && !scBusy) scMsg(s.error, true);
      $('#sc-links').innerHTML = s.urls.length
        ? `<div class="muted" style="font-size:13px">Link cho sinh viên (hoặc bấm nút <b>Màn hình GV</b> trên trang nộp bài):</div>`
          + s.urls.map((u) => `<div class="sc-link"><a href="${esc(u)}" target="_blank" rel="noopener">${esc(u)}</a>
            <button class="btn sm" type="button" data-copy="${esc(u)}">${ic('copy')} Chép</button></div>`).join('')
        : '';
    } catch (err) { scMsg(err.message, true); }
    scTimer = setTimeout(refreshScreen, 3000);
  }
  $('#sc-links').addEventListener('click', (e) => {
    const b = e.target.closest('[data-copy]');
    if (b) copyText(b.dataset.copy).then(() => scMsg(`Đã sao chép: ${b.dataset.copy}`));
  });

  async function scAction(action, label) {
    if (scBusy) return;
    scBusy = true;
    ['#sc-start', '#sc-stop', '#sc-apply'].forEach((s) => { $(s).disabled = true; });
    scMsg(`${label}…`);
    try {
      const r = await api(`/screen/${action}`, json('POST', scForm()));
      scMsg(r.message, !r.ok);
    } catch (err) { scMsg(err.message, true); }
    scBusy = false;
    refreshScreen();
  }
  $('#sc-start').onclick = () => scAction('start', 'Đang bật chiếu');
  $('#sc-stop').onclick = () => {
    if (confirm('Sinh viên sẽ không còn thấy màn hình của bạn. Dừng chiếu?')) scAction('stop', 'Đang dừng');
  };
  $('#sc-apply').onclick = () => scAction('restart', 'Đang khởi động lại');
  // Đang chiếu mà đổi màn hình: chuyển ngay; người xem tự kết nối lại sau vài giây.
  $('#sc-monitor').onchange = () => { if (scRunning) scAction('restart', 'Đang chuyển màn hình'); };

  LOADERS.screen = async () => { scMsg(''); await Promise.all([refreshScreen(true), pollQa()]); };

  // ---------------- Hỏi đáp: kiểm tra mỗi 4 giây trên mọi trang ----------------
  let qaTimer;
  let qaSeen = null;
  let titleTimer;
  const baseTitle = document.title;

  function beep() {
    try {
      const Ctx = window.AudioContext || window.webkitAudioContext;
      const ctx = beep.ctx || (beep.ctx = new Ctx());
      [0, 0.18].forEach((t, i) => {
        const o = ctx.createOscillator();
        const g = ctx.createGain();
        o.frequency.value = i ? 1046 : 784;
        g.gain.setValueAtTime(0.15, ctx.currentTime + t);
        g.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + t + 0.16);
        o.connect(g).connect(ctx.destination);
        o.start(ctx.currentTime + t);
        o.stop(ctx.currentTime + t + 0.17);
      });
    } catch { /* trình duyệt chặn âm thanh */ }
  }
  function flashTitle(text) {
    clearInterval(titleTimer);
    if (!document.hidden) return;
    let on = false;
    titleTimer = setInterval(() => { on = !on; document.title = on ? text : baseTitle; }, 1000);
  }
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) { clearInterval(titleTimer); document.title = baseTitle; }
  });

  function renderQa(items) {
    $('#qa-count').textContent = items.length;
    $('#qa-done-all').disabled = !items.length;
    $('#qa-list').innerHTML = items.length ? items.map((i) => `<li>
      <span class="qa-ic ${i.kind}">${ic(i.kind === 'hand' ? 'hand' : 'message')}</span>
      <div class="qa-body"><b>${esc(i.full_name || '?')}</b> <small>${esc([i.username, i.class_name].filter(Boolean).join(' · '))}
        · ${esc(i.created_at.slice(11, 16))}${i.client_ip ? ` · ${esc(String(i.client_ip).replace('::ffff:', ''))}` : ''}</small>
        <p>${i.kind === 'hand' ? '<i class="muted">Giơ tay</i>' : esc(i.content)}</p></div>
      <button class="btn sm" type="button" data-qa="${i.id}">${i.kind === 'hand' ? 'Hạ tay' : 'Đã trả lời'}</button></li>`).join('')
      : '<li class="qa-empty">Chưa có sinh viên nào giơ tay hoặc đặt câu hỏi.</li>';
  }

  async function pollQa() {
    clearTimeout(qaTimer);
    try {
      const r = await api('/screen/interactions');
      const badge = $('#qa-btn .badge');
      badge.hidden = !r.items.length;
      badge.textContent = r.items.length;
      if (qaSeen !== null && r.last_id > qaSeen && r.items.some((i) => i.id > qaSeen)) {
        const n = r.items.filter((i) => i.id > qaSeen).length;
        beep();
        flashTitle(`(${n}) Sinh viên hỏi`);
        $('#qa-btn').classList.remove('has-new');
        void $('#qa-btn').offsetWidth; // chạy lại hiệu ứng
        $('#qa-btn').classList.add('has-new');
      }
      qaSeen = r.last_id;
      if (onScreenPage()) renderQa(r.items);
    } catch { /* chưa đăng nhập / mất mạng */ }
    qaTimer = setTimeout(pollQa, 4000);
  }

  $('#qa-list').addEventListener('click', async (e) => {
    const b = e.target.closest('[data-qa]');
    if (!b) return;
    b.disabled = true;
    await api(`/screen/interactions/${b.dataset.qa}/done`, { method: 'POST' }).catch(() => {});
    pollQa();
  });
  $('#qa-done-all').onclick = async () => {
    await api('/screen/interactions/done-all', { method: 'POST' }).catch(() => {});
    pollQa();
  };

  // ---------------- Khởi động ----------------
  fetch('/api/teacher/me').then((r) => r.json()).then((d) => (d.authed ? showApp(d.mustChange) : showLogin()));
})();
