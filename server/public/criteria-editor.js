// Trình sửa tiêu chí dạng biểu mẫu. Dùng: const ed = new CriteriaEditor(rootEl, { loadKeyLines });
//   ed.load(obj) – nạp tiêu chí; ed.toText() – JSON; ed.setIssues(validateResult) – tô lỗi lên thẻ.
(() => {
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = (v) => (Math.round(v * 100) / 100).toLocaleString('vi-VN');

  const ALIGN = { left: 'Trái', center: 'Giữa', right: 'Phải', justify: 'Đều hai bên' };
  const TAB_ALIGN = { left: 'Trái', center: 'Giữa', right: 'Phải', decimal: 'Thập phân' };
  const TAB_LEADER = { dots: 'Dấu chấm ....', dashes: 'Gạch ----', lines: 'Gạch liền ___', none: 'Không' };
  const LS_RULE = { single: 'Đơn (1)', '1.5': '1,5 dòng', double: 'Đôi (2)', multiple: 'Bội số (dòng)',
    exactly: 'Chính xác (pt)', at_least: 'Tối thiểu (pt)' };

  // Danh mục thuộc tính: nhãn tiếng Việt + kiểu ô nhập
  const PROPS = {
    font: { label: 'Phông chữ', type: 'text', group: 'Ký tự' },
    size: { label: 'Cỡ chữ', type: 'number', unit: 'pt', tol: 0.5, group: 'Ký tự' },
    bold: { label: 'In đậm', type: 'bool', group: 'Ký tự' },
    italic: { label: 'In nghiêng', type: 'bool', group: 'Ký tự' },
    underline: { label: 'Gạch chân', type: 'bool', group: 'Ký tự' },
    superscript: { label: 'Chỉ số trên (x²)', type: 'list', group: 'Ký tự',
      hint: 'các ký tự phải là chỉ số trên, cách nhau dấu phẩy' },
    subscript: { label: 'Chỉ số dưới (H₂O)', type: 'list', group: 'Ký tự',
      hint: 'các ký tự phải là chỉ số dưới, cách nhau dấu phẩy' },
    alignment: { label: 'Căn lề', type: 'select', options: ALIGN, group: 'Đoạn' },
    left_indent_cm: { label: 'Thụt lề trái', type: 'number', unit: 'cm', tol: 0.1, group: 'Đoạn' },
    right_indent_cm: { label: 'Thụt lề phải', type: 'number', unit: 'cm', tol: 0.1, group: 'Đoạn' },
    first_line_cm: { label: 'Thụt dòng đầu', type: 'number', unit: 'cm', tol: 0.1, group: 'Đoạn' },
    hanging_cm: { label: 'Thụt treo', type: 'number', unit: 'cm', tol: 0.1, group: 'Đoạn' },
    space_before_pt: { label: 'Khoảng cách trước', type: 'number', unit: 'pt', tol: 2.83, group: 'Đoạn' },
    space_after_pt: { label: 'Khoảng cách sau', type: 'number', unit: 'pt', tol: 2.83, group: 'Đoạn' },
    line_spacing: { label: 'Giãn dòng', type: 'linespacing', group: 'Đoạn' },
    dot_leader_tab: { label: 'Tab dấu chấm dẫn', type: 'number', unit: 'cm', tol: 0.1, group: 'Tab',
      hint: 'đúng khi: có tab stop tại vị trí này với dấu chấm dẫn + có gõ Tab + không gõ dấu chấm bằng tay' },
    tab_stop: { label: 'Tab stop', type: 'tabstop', tol: 0.1, nokey: true, group: 'Tab' },
    no_hand_dots: { label: 'Không gõ dấu chấm bằng tay', type: 'fixed', group: 'Tab' },
  };
  const DOC_PROPS = {
    'page.paper': { label: 'Khổ giấy', type: 'select', options: { A4: 'A4', A3: 'A3', A5: 'A5', Letter: 'Letter', Legal: 'Legal' } },
    'page.orientation': { label: 'Hướng giấy', type: 'select', options: { portrait: 'Dọc', landscape: 'Ngang' } },
    'page.margin_top_cm': { label: 'Lề trên', type: 'number', unit: 'cm', tol: 0.1 },
    'page.margin_bottom_cm': { label: 'Lề dưới', type: 'number', unit: 'cm', tol: 0.1 },
    'page.margin_left_cm': { label: 'Lề trái', type: 'number', unit: 'cm', tol: 0.1 },
    'page.margin_right_cm': { label: 'Lề phải', type: 'number', unit: 'cm', tol: 0.1 },
    'page.columns': { label: 'Số cột', type: 'number' },
    'table.count': { label: 'Số bảng tối thiểu', type: 'number' },
  };
  const propInfo = (p) => PROPS[p] || DOC_PROPS[p] || { label: p, type: 'json' };

  // ---- truy cập theo đường dẫn "criteria.2.checks.0.value" ----
  function getAt(obj, path) { return path.split('.').reduce((o, k) => (o == null ? o : o[k]), obj); }
  function setAt(obj, path, val) {
    const ks = path.split('.');
    let o = obj;
    for (let i = 0; i < ks.length - 1; i++) {
      if (o[ks[i]] == null || typeof o[ks[i]] !== 'object') o[ks[i]] = /^\d+$/.test(ks[i + 1]) ? [] : {};
      o = o[ks[i]];
    }
    const last = ks[ks.length - 1];
    if (val === undefined) delete o[last]; else o[last] = val;
  }

  const scopeType = (s) => (s && s.document ? 'document' : s && s.region ? 'region' : 'texts');
  const lineHead = (t) => t.replace(/\x02/g, '').split('\t')[0].replace(/[.…\s]+$/, '').trim().slice(0, 60);

  class CriteriaEditor {
    constructor(root, opts) {
      this.root = root;
      this.opts = opts || {};
      this.data = null;
      this.openSet = new WeakSet();   // thẻ đang mở
      this.selSet = new WeakSet();    // thẻ được chọn (để gộp/xóa)
      this.advSet = new WeakSet();    // mục kiểm tra đang mở "nâng cao"
      this.issues = new Map();        // id tiêu chí -> [lỗi]
      this.general = [];
      this.keyLines = null;
      root.addEventListener('input', (e) => this.onInput(e));
      root.addEventListener('change', (e) => this.onInput(e, true));
      root.addEventListener('click', (e) => this.onClick(e));
      root.addEventListener('toggle', (e) => {
        const d = e.target.closest('details[data-i]');
        if (!d || e.target !== d) return;
        const c = this.data.criteria[+d.dataset.i];
        if (d.open) this.openSet.add(c); else this.openSet.delete(c);
      }, true);
    }

    load(obj) {
      this.data = obj && typeof obj === 'object' ? obj : {};
      if (!Array.isArray(this.data.criteria)) this.data.criteria = [];
      if (this.data.max_score == null) this.data.max_score = 10;
      if (this.common) this.data.max_score = this.common.max_score;   // thang điểm chung (Cài đặt)
      this.issues = new Map();
      this.general = [];
      this.render();
    }

    toText() { return JSON.stringify(this.data, null, 2); }

    setIssues(check) {
      this.issues = new Map();
      this.general = [];
      const add = (id, m) => { if (!this.issues.has(id)) this.issues.set(id, []); this.issues.get(id).push(m); };
      for (const p of (check && check.problems) || []) {
        const m = /Tiêu chí '([^']*)'/.exec(p);
        if (m) add(m[1], p.replace(/^Tiêu chí '[^']*': /, '')); else this.general.push(p);
      }
      const r = check && check.self_check;
      if (r) for (const c of r.criteria) for (const e of c.errors) add(c.id, e);
      for (const c of this.data.criteria) if (this.issues.has(c.id)) this.openSet.add(c);
      this.render();
    }

    // -------------------------------------------------------------------
    render() {
      const d = this.data;
      const tol = d.tolerance || {};
      this.root.innerHTML = `
        <div class="ce-settings">
          <label>Tên bài<input data-path="title" value="${esc(d.title)}" placeholder="vd: Biên bản"></label>
          ${this.common ? (() => { const w = this.common; const n = (v) => String(v).replace('.', ','); return `<div class="ce-common">
            Thông số chung: thang điểm <b>${n(w.max_score)}</b> · ghép dòng <b>${n(w.match_threshold)}%</b> ·
            dung sai cỡ chữ <b>${n(w.size)} pt</b> · lề/khoảng cách <b>${n(w.length_cm)} cm</b> · tab <b>${n(w.tab_cm)} cm</b>
            <button type="button" class="link" data-goto="system" title="Đổi ở Cài đặt (áp dụng cho mọi bài Word)">Đổi ở Cài đặt</button></div>`; })()
  : `<label>Thang điểm<input type="number" step="0.5" min="1" data-path="max_score" data-kind="num" value="${esc(d.max_score)}"></label>
          <label title="Độ giống nội dung tối thiểu (0–100) để ghép 1 dòng bài làm với đáp án">Ngưỡng ghép dòng (%)
            <input type="number" min="30" max="100" data-path="match_threshold" data-kind="num" value="${esc(d.match_threshold ?? 60)}"></label>
          <label>Dung sai cỡ chữ (pt)<input type="number" step="0.1" data-path="tolerance.size" data-kind="numopt" value="${esc(tol.size ?? '')}" placeholder="0,5"></label>
          <label>Dung sai lề/khoảng cách (cm)<input type="number" step="0.05" data-path="tolerance.length_cm" data-kind="numopt" value="${esc(tol.length_cm ?? '')}" placeholder="0,1"></label>
          <label>Dung sai tab (cm)<input type="number" step="0.05" data-path="tolerance.tab_cm" data-kind="numopt" value="${esc(tol.tab_cm ?? '')}" placeholder="0,1"></label>`}
        </div>
        <div class="ce-toolbar">
          <button type="button" class="btn sm primary" data-act="add">+ Thêm tiêu chí</button>
          <button type="button" class="btn sm" data-act="merge" title="Gộp các tiêu chí đã tích chọn thành 1">Gộp đã chọn</button>
          <button type="button" class="btn sm danger" data-act="delsel">Xóa đã chọn</button>
          <button type="button" class="btn sm" data-act="even">Chia đều điểm</button>
          <button type="button" class="btn sm" data-act="expand">Mở tất cả</button>
          <button type="button" class="btn sm" data-act="collapse">Thu gọn</button>
          <span class="ce-total">${this.totalHtml()}</span>
        </div>
        ${this.general.length ? `<div class="status error">${this.general.map(esc).join('<br>')}</div>` : ''}
        <div class="ce-list">${d.criteria.map((c, i) => this.renderCrit(c, i)).join('')
          || '<p class="muted">Chưa có tiêu chí. Bấm "+ Thêm tiêu chí" hoặc "Sinh nháp từ đáp án".</p>'}</div>`;
    }

    scopeSummary(s) {
      const t = scopeType(s);
      if (t === 'document') return 'Toàn văn bản';
      if (t === 'region') return `Vùng "${s.region.from || 'đầu'}" → "${s.region.to || 'hết'}"`;
      const n = (s.texts || []).length;
      return n === 1 ? `Dòng "${s.texts[0]}"` : `${n} dòng`;
    }

    renderCrit(c, i) {
      const iss = this.issues.get(c.id) || [];
      const s = c.scope || {};
      const st = scopeType(s);
      const props = st === 'document' ? DOC_PROPS : PROPS;
      return `<details class="ce-card ${iss.length ? 'has-issue' : ''}" data-i="${i}" ${this.openSet.has(c) ? 'open' : ''}>
        <summary>
          <input type="checkbox" data-act="sel" data-i="${i}" ${this.selSet.has(c) ? 'checked' : ''} title="Chọn để gộp/xóa">
          <span class="ce-no">${i + 1}</span>
          <span class="ce-desc">${esc(c.description || '(chưa có mô tả)')}</span>
          <span class="ce-meta">${esc(this.scopeSummary(s))} · ${(c.checks || []).length} kiểm tra</span>
          ${iss.length ? `<span class="pill error">${iss.length} lỗi</span>` : ''}
          <span class="ce-pts">${num(Number(c.points) || 0)} đ</span>
        </summary>
        <div class="ce-body">
          ${iss.length ? `<ul class="ce-issues">${iss.map((m) => `<li>${esc(m)}</li>`).join('')}</ul>` : ''}
          <div class="ce-row ce-head">
            <label class="grow">Mô tả (sinh viên nhìn thấy)<input data-path="criteria.${i}.description" value="${esc(c.description)}"></label>
            <label class="w-sm">Điểm<input type="number" step="0.25" min="0" data-path="criteria.${i}.points" data-kind="num" value="${esc(c.points ?? 1)}"></label>
            <label class="w-md">Cách tính<select data-path="criteria.${i}.scoring" data-kind="scoring">
              <option value="proportional" ${c.scoring !== 'all_or_nothing' ? 'selected' : ''}>Theo tỉ lệ mục đạt</option>
              <option value="all_or_nothing" ${c.scoring === 'all_or_nothing' ? 'selected' : ''}>Đúng hết mới có điểm</option>
            </select></label>
            <label class="w-sm">Mã<input data-path="criteria.${i}.id" value="${esc(c.id)}"></label>
          </div>

          <div class="ce-section">
            <div class="ce-sec-title">Áp dụng cho</div>
            <div class="ce-row">
              <select data-act="scopetype" data-i="${i}">
                <option value="texts" ${st === 'texts' ? 'selected' : ''}>Các dòng cụ thể</option>
                <option value="region" ${st === 'region' ? 'selected' : ''}>Một vùng liên tiếp</option>
                <option value="document" ${st === 'document' ? 'selected' : ''}>Toàn văn bản (trang, bảng)</option>
              </select>
              ${st === 'texts' ? `
                <select data-path="criteria.${i}.scope.match" data-kind="match" title="Cách so khớp với dòng trong đáp án">
                  <option value="startswith" ${!s.match || s.match === 'startswith' ? 'selected' : ''}>Dòng bắt đầu bằng</option>
                  <option value="contains" ${s.match === 'contains' ? 'selected' : ''}>Dòng có chứa</option>
                  <option value="exact" ${s.match === 'exact' ? 'selected' : ''}>Dòng trùng khớp</option>
                </select>
                <label class="chk"><input type="checkbox" data-path="criteria.${i}.scope.all" data-kind="boolopt" ${s.all ? 'checked' : ''}> áp cho mọi dòng trùng</label>
                <button type="button" class="btn sm" data-act="pick" data-i="${i}">+ Chọn dòng từ đáp án</button>` : ''}
            </div>
            ${st === 'texts' ? `<div class="ce-lines">${(s.texts || []).map((t, k) => `
                <span class="ce-line"><input data-path="criteria.${i}.scope.texts.${k}" value="${esc(t)}">
                <button type="button" class="ce-x" data-act="rmline" data-i="${i}" data-k="${k}" title="Bỏ dòng này">×</button></span>`).join('')}
                <button type="button" class="btn sm" data-act="addline" data-i="${i}">+ Gõ thêm dòng</button></div>` : ''}
            ${st === 'region' ? `<div class="ce-row">
                <label class="grow">Từ dòng bắt đầu bằng<input data-path="criteria.${i}.scope.region.from" value="${esc(s.region.from)}"></label>
                <button type="button" class="btn sm" data-act="pickone" data-i="${i}" data-field="from">Chọn…</button>
                <label class="grow">Đến dòng bắt đầu bằng (để trống = hết bài)<input data-path="criteria.${i}.scope.region.to" data-kind="stropt" value="${esc(s.region.to)}"></label>
                <button type="button" class="btn sm" data-act="pickone" data-i="${i}" data-field="to">Chọn…</button></div>` : ''}
            ${st === 'document' ? '<p class="muted">Kiểm tra định dạng trang (khổ giấy, hướng, lề…) và số bảng.</p>' : ''}
          </div>

          <div class="ce-section">
            <div class="ce-sec-title">Kiểm tra</div>
            ${(c.checks || []).map((ch, j) => this.renderCheck(c, ch, i, j, props, s)).join('')}
            <button type="button" class="btn sm" data-act="addcheck" data-i="${i}">+ Thêm mục kiểm tra</button>
          </div>

          <div class="ce-actions">
            <button type="button" class="btn sm" data-act="up" data-i="${i}" ${i === 0 ? 'disabled' : ''}>↑ Lên</button>
            <button type="button" class="btn sm" data-act="down" data-i="${i}" ${i === this.data.criteria.length - 1 ? 'disabled' : ''}>↓ Xuống</button>
            <button type="button" class="btn sm" data-act="dup" data-i="${i}">Nhân bản</button>
            <button type="button" class="btn sm danger" data-act="del" data-i="${i}">Xóa tiêu chí</button>
          </div>
        </div>
      </details>`;
    }

    renderCheck(c, ch, i, j, props, scope) {
      const p = propInfo(ch.property);
      const base = `criteria.${i}.checks.${j}`;
      const groups = {};
      for (const [k, v] of Object.entries(props)) (groups[v.group || ''] ||= []).push([k, v]);
      const known = ch.property in props;
      const opts = Object.entries(groups).map(([g, list]) => {
        const o = list.map(([k, v]) => `<option value="${k}" ${k === ch.property ? 'selected' : ''}>${esc(v.label)}</option>`).join('');
        return g ? `<optgroup label="${esc(g)}">${o}</optgroup>` : o;
      }).join('') + (known ? '' : `<option selected value="${esc(ch.property)}">${esc(ch.property)}</option>`);
      const isKey = ch.value === '$key' || (ch.value === undefined && p.type !== 'fixed');
      const keyBox = p.type === 'fixed' || p.nokey ? '' : `<label class="chk" title="Lấy đúng giá trị trong file đáp án">
        <input type="checkbox" data-act="keytoggle" data-i="${i}" data-j="${j}" ${isKey ? 'checked' : ''}> theo đáp án</label>`;
      const adv = this.advSet.has(ch);
      const texts = scope.texts || [];
      return `<div class="ce-check">
        <select data-act="prop" data-i="${i}" data-j="${j}">${opts}</select>
        <div class="ce-val">${isKey && keyBox ? '<span class="muted">giống file đáp án</span>' : this.valueEditor(p, ch, base)}${keyBox}</div>
        ${p.tol != null ? `<label class="ce-tol" title="Bỏ trống = dùng dung sai chung">±<input type="number" step="0.05" data-path="${base}.tolerance" data-kind="numopt" value="${esc(ch.tolerance ?? '')}" placeholder="${String(p.tol).replace('.', ',')}">${p.unit || ''}</label>` : '<span class="ce-tol"></span>'}
        <button type="button" class="btn sm ${ch.only || ch.part ? 'primary' : ''}" data-act="adv" data-i="${i}" data-j="${j}" title="Chỉ áp cho một số dòng / một phần chữ">⋯</button>
        <button type="button" class="ce-x" data-act="delcheck" data-i="${i}" data-j="${j}" title="Xóa mục này">×</button>
        ${p.hint ? `<div class="ce-hint">${esc(p.hint)}</div>` : ''}
        ${adv ? `<div class="ce-adv">
          ${texts.length > 1 ? `<div>Chỉ áp cho các dòng: ${texts.map((t) => `<label class="chk"><input type="checkbox" data-act="only" data-i="${i}" data-j="${j}" value="${esc(t)}" ${!ch.only || ch.only.includes(t) ? 'checked' : ''}> ${esc(t)}</label>`).join(' ')}</div>` : ''}
          <label>Chỉ xét phần chữ khớp biểu thức (regex, vd <code>\\(.*\\)</code> = phần trong ngoặc)
            <input data-path="${base}.part" data-kind="stropt" value="${esc(ch.part)}"></label>
        </div>` : ''}
      </div>`;
    }

    valueEditor(p, ch, base) {
      const v = ch.value;
      switch (p.type) {
        case 'bool':
          return `<select data-path="${base}.value" data-kind="bool">
            <option value="true" ${v === true ? 'selected' : ''}>Có</option>
            <option value="false" ${v === false ? 'selected' : ''}>Không</option></select>`;
        case 'number':
          return `<input type="number" step="0.1" class="w-num" data-path="${base}.value" data-kind="num" value="${esc(v)}"> ${p.unit || ''}`;
        case 'select':
          return `<select data-path="${base}.value">${Object.entries(p.options).map(([k, l]) =>
            `<option value="${k}" ${k === v ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select>`;
        case 'list':
          return `<input class="w-md" data-path="${base}.value" data-kind="list" value="${esc((Array.isArray(v) ? v : []).join(', '))}" placeholder="vd: 1, 2, 3">`;
        case 'linespacing': {
          const o = v && typeof v === 'object' ? v : { rule: 'single' };
          const pt = o.rule === 'exactly' || o.rule === 'at_least';
          return `<select data-path="${base}.value.rule" data-kind="lsrule">${Object.entries(LS_RULE).map(([k, l]) =>
            `<option value="${k}" ${k === o.rule ? 'selected' : ''}>${l}</option>`).join('')}</select>
            ${o.rule === 'multiple' || pt ? `<input type="number" step="0.1" class="w-num" data-path="${base}.value.${pt ? 'value_pt' : 'lines'}" data-kind="num" value="${esc(pt ? o.value_pt : o.lines)}"> ${pt ? 'pt' : 'dòng'}` : ''}`;
        }
        case 'tabstop': {
          const o = v && typeof v === 'object' ? v : {};
          return `tại <input type="number" step="0.1" class="w-num" data-path="${base}.value.pos_cm" data-kind="num" value="${esc(o.pos_cm)}"> cm,
            căn <select data-path="${base}.value.align" data-kind="stropt"><option value="">(bất kỳ)</option>${Object.entries(TAB_ALIGN).map(([k, l]) =>
              `<option value="${k}" ${k === o.align ? 'selected' : ''}>${l}</option>`).join('')}</select>,
            dẫn <select data-path="${base}.value.leader" data-kind="stropt"><option value="">(bất kỳ)</option>${Object.entries(TAB_LEADER).map(([k, l]) =>
              `<option value="${k}" ${k === o.leader ? 'selected' : ''}>${l}</option>`).join('')}</select>`;
        }
        case 'fixed':
          return '<span class="muted">bắt buộc</span>';
        case 'text':
          return `<input class="w-md" data-path="${base}.value" value="${esc(v)}">`;
        default:
          return `<input class="w-md" data-path="${base}.value" data-kind="json" value="${esc(JSON.stringify(v))}">`;
      }
    }

    // -------------------------------------------------------------------
    onInput(e, isChange) {
      const t = e.target;
      const path = t.dataset.path;
      if (!path) {
        if (isChange) this.onChangeAct(t);
        return;
      }
      const kind = t.dataset.kind;
      let v = t.type === 'checkbox' ? t.checked : t.value;
      switch (kind) {
        case 'num': v = v === '' ? undefined : Number(v); break;
        case 'numopt': v = v === '' ? undefined : Number(v); break;
        case 'bool': v = v === 'true'; break;
        case 'boolopt': v = v ? true : undefined; break;
        case 'stropt': v = v.trim() === '' ? undefined : v; break;
        case 'match': v = v === 'startswith' ? undefined : v; break;
        case 'scoring': v = v === 'proportional' ? undefined : v; break;
        case 'list': v = v.split(',').map((x) => x.trim()).filter(Boolean); break;
        case 'json': try { v = JSON.parse(v); } catch { return; } break;
        default: break;
      }
      setAt(this.data, path, v);
      if (path.startsWith('tolerance.') && this.data.tolerance && !Object.keys(this.data.tolerance).length) {
        delete this.data.tolerance;
      }
      // Cập nhật tiêu đề thẻ / tổng điểm mà không vẽ lại (giữ con trỏ)
      const m = /^criteria\.(\d+)\.(description|points)$/.exec(path);
      if (m) {
        const card = this.root.querySelector(`details[data-i="${m[1]}"]`);
        const c = this.data.criteria[+m[1]];
        if (m[2] === 'description') card.querySelector('.ce-desc').textContent = c.description || '(chưa có mô tả)';
        else {
          card.querySelector('.ce-pts').textContent = `${num(Number(c.points) || 0)} đ`;
          this.updateTotal();
        }
      }
      if (path === 'max_score') this.updateTotal();
      if (isChange && kind === 'lsrule') this.render();
    }

    totalHtml() {
      const d = this.data;
      const total = d.criteria.reduce((s, c) => s + (Number(c.points) || 0), 0);
      return `${d.criteria.length} tiêu chí · tổng <b>${num(total)}</b> điểm
        ${total && Math.abs(total - d.max_score) > 0.01 ? `<span class="muted">(quy đổi về thang ${num(d.max_score || 0)})</span>` : ''}`;
    }

    updateTotal() {
      const el = this.root.querySelector('.ce-total');
      if (el) el.innerHTML = this.totalHtml();
    }

    onChangeAct(t) {
      const act = t.dataset.act;
      const i = +t.dataset.i;
      const j = +t.dataset.j;
      const c = this.data.criteria[i];
      if (act === 'sel') { if (t.checked) this.selSet.add(c); else this.selSet.delete(c); return; }
      if (act === 'prop') {
        const p = propInfo(t.value);
        c.checks[j] = { property: t.value, value: p.type === 'fixed' ? true : p.nokey ? { pos_cm: 16, leader: 'dots' } : '$key' };
      } else if (act === 'keytoggle') {
        const ch = c.checks[j];
        const p = propInfo(ch.property);
        ch.value = t.checked ? '$key' : ({ bool: true, number: 0, select: Object.keys(p.options || {})[0],
          list: [], linespacing: { rule: 'single' }, text: '' })[p.type];
      } else if (act === 'scopetype') {
        const was = scopeType(c.scope);
        if (t.value === 'texts') c.scope = { texts: was === 'texts' ? c.scope.texts : [] };
        if (t.value === 'region') c.scope = { region: { from: (c.scope.texts || [])[0] || '' } };
        if (t.value === 'document') c.scope = { document: true };
        const allowed = t.value === 'document' ? DOC_PROPS : PROPS;
        c.checks = (c.checks || []).filter((ch) => ch.property in allowed);
        if (!c.checks.length) c.checks.push(t.value === 'document' ? { property: 'page.paper', value: '$key' } : { property: 'bold', value: '$key' });
      } else if (act === 'only') {
        const ch = c.checks[j];
        const boxes = [...t.closest('.ce-adv').querySelectorAll('input[data-act="only"]')];
        const sel = boxes.filter((b) => b.checked).map((b) => b.value);
        if (sel.length === boxes.length) delete ch.only; else ch.only = sel;
        return;
      } else return;
      this.render();
    }

    async onClick(e) {
      const selBox = e.target.closest('summary input[data-act="sel"]');
      if (selBox) {
        // Ô chọn nằm trong <summary>: chặn đóng/mở thẻ, tự đổi trạng thái chọn
        e.preventDefault();
        const c = this.data.criteria[+selBox.dataset.i];
        const now = !this.selSet.has(c);
        if (now) this.selSet.add(c); else this.selSet.delete(c);
        setTimeout(() => { selBox.checked = now; });
        return;
      }
      const b = e.target.closest('button[data-act]');
      if (!b) return;
      e.preventDefault();
      const act = b.dataset.act;
      const i = +b.dataset.i;
      const j = +b.dataset.j;
      const L = this.data.criteria;
      const c = L[i];
      switch (act) {
        case 'add': {
          const n = { id: `tc${L.length + 1}`, description: 'Tiêu chí mới', points: 1, scope: { texts: [] },
            checks: [{ property: 'bold', value: '$key' }] };
          L.push(n);
          this.openSet.add(n);
          break;
        }
        case 'del':
          if (!confirm(`Xóa tiêu chí "${c.description}"?`)) return;
          L.splice(i, 1);
          break;
        case 'dup': {
          const n = JSON.parse(JSON.stringify(c));
          n.id = `${c.id || 'tc'}_2`;
          L.splice(i + 1, 0, n);
          this.openSet.add(n);
          break;
        }
        case 'up': [L[i - 1], L[i]] = [L[i], L[i - 1]]; break;
        case 'down': [L[i + 1], L[i]] = [L[i], L[i + 1]]; break;
        case 'addcheck': c.checks.push({ property: 'bold', value: '$key' }); break;
        case 'delcheck': c.checks.splice(j, 1); break;
        case 'adv': { const ch = c.checks[j]; if (this.advSet.has(ch)) this.advSet.delete(ch); else this.advSet.add(ch); break; }
        case 'addline': (c.scope.texts ||= []).push(''); break;
        case 'rmline': c.scope.texts.splice(+b.dataset.k, 1); break;
        case 'expand': L.forEach((x) => this.openSet.add(x)); break;
        case 'collapse': L.forEach((x) => this.openSet.delete(x)); break;
        case 'even': {
          const each = Math.round((this.data.max_score / L.length) * 100) / 100;
          L.forEach((x) => { x.points = each; });
          break;
        }
        case 'delsel': {
          const sel = L.filter((x) => this.selSet.has(x));
          if (!sel.length) return alert('Hãy tích chọn các tiêu chí cần xóa (ô vuông ở đầu mỗi thẻ).');
          if (!confirm(`Xóa ${sel.length} tiêu chí đã chọn?`)) return;
          this.data.criteria = L.filter((x) => !this.selSet.has(x));
          break;
        }
        case 'merge': this.merge(); break;
        case 'pick': {
          const picked = await this.pick(true);
          if (!picked) return;
          c.scope.texts = [...(c.scope.texts || []).filter(Boolean), ...picked.filter((t) => !(c.scope.texts || []).includes(t))];
          break;
        }
        case 'pickone': {
          const picked = await this.pick(false);
          if (!picked) return;
          if (b.dataset.field === 'from') c.scope.region.from = picked[0]; else c.scope.region.to = picked[0];
          break;
        }
        default: return;
      }
      this.render();
    }

    merge() {
      const L = this.data.criteria;
      const sel = L.filter((x) => this.selSet.has(x));
      if (sel.length < 2) return alert('Hãy tích chọn ít nhất 2 tiêu chí để gộp.');
      if (sel.some((x) => scopeType(x.scope) !== 'texts')) return alert('Chỉ gộp được các tiêu chí áp dụng cho "Các dòng cụ thể".');
      const base = JSON.parse(JSON.stringify(sel[0]));
      const texts = [];
      const checks = [];
      const seen = new Set();
      let pts = 0;
      for (const x of sel) {
        pts += Number(x.points) || 0;
        for (const t of x.scope.texts || []) if (!texts.includes(t)) texts.push(t);
        for (const ch of x.checks || []) {
          const k = JSON.stringify(ch);
          if (!seen.has(k)) { seen.add(k); checks.push(JSON.parse(k)); }
        }
      }
      base.scope = { ...base.scope, texts };
      base.checks = checks;
      base.points = Math.round(pts * 100) / 100;
      if (sel.some((x) => x.scope.all)) base.scope.all = true;
      const at = L.indexOf(sel[0]);
      this.data.criteria = L.filter((x) => !this.selSet.has(x));
      this.data.criteria.splice(at, 0, base);
      this.openSet.add(base);
      this.selSet = new WeakSet();
    }

    // Hộp chọn dòng từ file đáp án
    async pick(multi) {
      if (!this.keyLines) {
        try { this.keyLines = await this.opts.loadKeyLines(); } catch (err) { alert(err.message); return null; }
      }
      return new Promise((resolve) => {
        const dlg = document.createElement('dialog');
        dlg.className = 'ce-picker';
        const chips = (l) => [
          l.bold ? 'Đậm' : '', l.italic ? 'Nghiêng' : '', l.underline ? 'Gạch chân' : '',
          l.size ? `${String(l.size).replace('.', ',')}pt` : '', ALIGN[l.alignment] ? `Căn ${ALIGN[l.alignment].toLowerCase()}` : '',
          l.dot_tab ? `Tab chấm ${String(l.dot_tab).replace('.', ',')}cm` : '',
          l.superscript.length ? `Chỉ số trên: ${l.superscript.join(' ')}` : '', l.in_table ? 'Trong bảng' : '',
        ].filter(Boolean).map((x) => `<span class="chip">${esc(x)}</span>`).join('');
        dlg.innerHTML = `<div class="dlg-head"><b>Chọn dòng trong file đáp án</b>
            <button type="button" class="btn sm" data-x="cancel">Đóng</button></div>
          <div class="dlg-body">
            <input class="ce-search" placeholder="Tìm…" autofocus>
            <div class="ce-pick-list">${this.keyLines.map((l, k) => `
              <label class="ce-pick" data-text="${esc(l.text.toLowerCase())}">
                <input type="${multi ? 'checkbox' : 'radio'}" name="pk" value="${k}">
                <span><span class="ce-pick-text">${esc(l.text.replace(/\t/g, ' → ')) || '(trống)'}</span>${chips(l)}</span>
              </label>`).join('')}</div>
          </div>
          <div class="dlg-foot"><button type="button" class="btn primary" data-x="ok">${multi ? 'Thêm các dòng đã chọn' : 'Chọn'}</button></div>`;
        document.body.appendChild(dlg);
        const done = (v) => { dlg.close(); dlg.remove(); resolve(v); };
        dlg.querySelector('.ce-search').addEventListener('input', (ev) => {
          const q = ev.target.value.toLowerCase();
          dlg.querySelectorAll('.ce-pick').forEach((x) => { x.hidden = q && !x.dataset.text.includes(q); });
        });
        dlg.addEventListener('click', (ev) => {
          const x = ev.target.closest('[data-x]');
          if (!x) return;
          if (x.dataset.x === 'cancel') return done(null);
          const sel = [...dlg.querySelectorAll('input[name=pk]:checked')].map((inp) => lineHead(this.keyLines[+inp.value].text));
          done(sel.length ? sel : null);
        });
        dlg.addEventListener('cancel', () => done(null));
        dlg.showModal();
      });
    }
  }

  window.CriteriaEditor = CriteriaEditor;
})();
