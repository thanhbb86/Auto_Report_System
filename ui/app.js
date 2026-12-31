/* ============================================================================
   BHPP REPORT AUTO — UI/UX PRO MAX FRONTEND CONTROLLER (pywebview)
   ============================================================================ */
(function () {
  'use strict';

  const state = {
    version: '2.0.0',
    buildInfo: { version: '2.0.0', build_id: 'dev', built_at: '' },
    isFrozen: false,
    dataDir: '',
    authenticated: false,
    role: 'Admin',
    roleMeta: null,
    config: null,
    dashboard: null,
    credsStatus: { exists: false, email: 'Chưa nạp credentials.json', path: '' },
    autostartOs: false,
    theme: 'dark',
    page: 'dashboard',
    subtabs: { cv1: 'bao_cao_1', cv2: 'thuy_van', cv3: 'cv3_1', cv4: 'khung_0730' },
    dashSearch: '',
    dashFilter: 'all',
    dashSignature: '',
    selectedDashId: null,
    logIndex: 0,
    logs: [],
    logCollapsed: false,
    zaloPreviews: {},
    updateCheck: null,
    updateProgress: { active: false, pct: 0, msg: 'Sẵn sàng kiểm tra bản cập nhật mới.', isError: false },
    activeAlert: null,
    loginModeSwitch: false,
    loginSelectedRole: 'Admin',
    dirty: false,
  };

  // Timer & flush handler cho tự động lưu tức thì các ô nhập tay CV4.1 / CV4.2 (tránh rò rỉ timer)
  let _cv4ManualSaveTimer = null;
  let _cv4FlushPending = null;
  let _cv4SaveSeq = 0;

  function _clearCv4ManualSaveTimer() {
    if (_cv4ManualSaveTimer !== null) {
      clearTimeout(_cv4ManualSaveTimer);
      _cv4ManualSaveTimer = null;
    }
  }

  const PAGE_META = {
    dashboard: ['Dashboard Quản Lý Tổng Quan', 'Theo dõi trạng thái thời gian thực và điều khiển các công việc tự động hóa'],
    cv1: ['Công Việc 1: Gửi Email Báo Cáo', 'Tự động tìm file từ Google Drive / máy tính, kiểm tra Excel và gửi qua OWA Chrome'],
    cv2: ['Công Việc 2: Upload Biểu Mẫu NSMO', 'Đăng nhập portal.nsmo.vn, điều hướng cbtt.nsmo.vn, kiểm tra và công bố 3 biểu mẫu'],
    cv3: ['Công Việc 3: Điền 3 Web Form Thủy Văn', 'Tự động điền số liệu định kỳ 01h / 07h / 13h / 19h lên 3 cổng thông tin thủy văn'],
    cv4: ['Công Việc 4: Báo Cáo Zalo PC', 'Gửi báo cáo sáng/chiều và file Excel chốt công tơ cuối ngày qua ứng dụng Zalo PC (Zalo.exe)'],
    admin: ['Quản Trị Hệ Thống & Phân Quyền', 'Quản lý tài khoản Admin / Operater, khóa Google Drive API và hành vi ứng dụng'],
  };

  const ZALO_SLOT_CELLS = {
    khung_0730: [
      ['A3', 'Báo cáo sáng (A3)'], ['B3', 'MNHĐN 07h00 (B3)'], ['C3', 'Qv (C3)'],
      ['D3', 'Qvtb (D3)'], ['E3', 'MNHBB (E3)'], ['G2', 'SL 171ĐN (G2)'],
      ['H2', 'SL 171BB (H2)'], ['K2', 'Tổn thất % (K2)'], ['A2', 'Đến hết ngày (A2)'],
      ['I2', 'SL đầu tháng (I2)'], ['J2', 'SL đầu năm (J2)'], ['L3', 'Tổng P tổ máy (L3)'],
      ['M3', 'H1 phát (M3)'], ['N3', 'H2 phát (N3)'], ['O3', 'Ca đêm (O3)'], ['P3', 'Thiết bị (P3)'],
    ],
    khung_1630: [
      ['A10', 'Báo cáo chiều (A10)'], ['B10', 'MNHĐN 16h00 (B10)'], ['C10', 'Qv (C10)'],
      ['D10', 'MNHBB (D10)'], ['E10', 'Tổng P (E10)'], ['F10', 'H1 phát (F10)'],
      ['G10', 'H2 phát (G10)'], ['H10', 'Ca đêm (H10)'], ['I10', 'Thiết bị (I10)'],
    ],
  };

  const api = () => window.pywebview && window.pywebview.api;

  function esc(val) {
    return String(val == null ? '' : val)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function stripTitleParens(val) {
    return String(val == null ? '' : val).replace(/\s*\([^)]*\)/g, '').trim();
  }

  function isAdmin() {
    return state.role === 'Admin';
  }

  function toast(msg, type = 'info') {
    const stack = document.getElementById('toast-stack');
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    const icoName = type === 'success' ? 'checkCircle' : type === 'error' ? 'xCircle' : type === 'warning' ? 'alertTriangle' : 'bell';
    el.innerHTML = `${window.icon(icoName)}<div style="flex:1">${esc(msg)}</div>`;
    stack.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transform = 'translateX(12px)';
      setTimeout(() => el.remove(), 220);
    }, 3600);
  }

  function hydrateStaticIcons() {
    document.querySelectorAll('[data-icon]').forEach((el) => {
      const name = el.getAttribute('data-icon');
      if (name && window.ICONS[name]) el.innerHTML = window.icon(name);
    });
  }

  function applyTheme(theme) {
    state.theme = theme === 'light' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', state.theme);
    const ico = document.getElementById('theme-toggle-ico');
    const txt = document.getElementById('theme-toggle-txt');
    if (ico) ico.innerHTML = window.icon(state.theme === 'dark' ? 'sun' : 'moon', 'ico ico-sm');
    if (txt) txt.textContent = state.theme === 'dark' ? 'Sáng' : 'Tối';
  }

  function updateSidebarRoleUI() {
    const nameEl = document.getElementById('sidebar-role-name');
    const descEl = document.getElementById('sidebar-role-desc');
    const avatarEl = document.getElementById('sidebar-role-avatar');
    nameEl.textContent = state.role;
    descEl.textContent = isAdmin() ? 'Toàn quyền hệ thống' : 'Vận hành CV1–CV4';
    avatarEl.className = `role-avatar ${isAdmin() ? 'admin' : ''}`;
    avatarEl.innerHTML = window.icon(isAdmin() ? 'shield' : 'sliders');
  }

  function setPage(pageKey, subtabKey = null) {
    state.page = pageKey;
    if (subtabKey && state.subtabs[pageKey] !== undefined) {
      state.subtabs[pageKey] = subtabKey;
    }
    document.querySelectorAll('#sidebar-nav .nav-item').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-page') === pageKey);
    });
    const [t, s] = PAGE_META[pageKey] || ['BHPP Report Auto', ''];
    document.getElementById('topbar-title').textContent = t;
    document.getElementById('topbar-sub').textContent = s;
    renderCurrentPage();
  }

  function renderCurrentPage() {
    const root = document.getElementById('workspace-root');
    if (!state.config) {
      root.innerHTML = '<div class="card">Đang tải cấu hình hệ thống...</div>';
      return;
    }
    if (state.page === 'dashboard') renderDashboard(root);
    else if (state.page === 'cv1') renderCV1(root);
    else if (state.page === 'cv2') renderCV2(root);
    else if (state.page === 'cv3') renderCV3(root);
    else if (state.page === 'cv4') renderCV4(root);
    else if (state.page === 'admin') renderAdmin(root);
  }

  /* ==================== DASHBOARD ==================== */
  function badgeHtml(kind, text) {
    return `<span class="badge badge-${kind}"><span class="badge-dot"></span>${esc(text)}</span>`;
  }

  function renderDashboard(root) {
    const dash = state.dashboard || { kpi: {}, groups: [] };
    const kpi = dash.kpi || { total_subtasks: 12, total_slots: 0, auto_on: 0, data_ready: 0, success: 0, pending_or_fail: 0 };
    const q = state.dashSearch.trim().toLowerCase();
    const flt = state.dashFilter;

    let rowsHtml = '';
    (dash.groups || []).forEach((grp) => {
      const visibleItems = (grp.rows || []).filter((r) => {
        if (q && !(r.name.toLowerCase().includes(q) || (r.detail || '').toLowerCase().includes(q) || (r.time || '').includes(q))) {
          return false;
        }
        if (flt === 'auto_on') return r.auto_on;
        if (flt === 'auto_off') return !r.auto_on;
        if (flt === 'success') return r.send_state === 'success';
        if (flt === 'pending') return r.send_state !== 'success';
        return true;
      });
      if (visibleItems.length === 0 && (q || flt !== 'all')) return;

      rowsHtml += `
        <tr class="group-row">
          <td colspan="3">
            <div style="display:flex;align-items:center;gap:8px">
              ${window.icon('folder', 'ico ico-sm')}
              <span>${esc(grp.title)}</span>
              <span class="badge badge-muted mono">${grp.subtask_count} mục</span>
            </div>
          </td>
          <td>
            <label class="switch-wrap" title="Bật / Tắt tự động toàn nhóm">
              <button type="button" class="switch ${grp.auto_on ? 'on' : ''}" data-action="toggle-group" data-group="${esc(grp.group_key)}" aria-label="Bật tắt nhóm ${esc(grp.title)}"></button>
              <span class="mono" style="font-size:11.5px;color:${grp.auto_on ? 'var(--color-accent)' : 'var(--color-destructive)'}">${grp.auto_on ? 'BẬT' : 'TẮT'}</span>
            </label>
          </td>
          <td colspan="2" style="color:var(--color-muted-foreground);font-size:12px">Điều khiển tự động cấp nhóm</td>
        </tr>`;

      visibleItems.forEach((r) => {
        const dataKind = r.data_ready ? 'success' : 'warning';
        const sendKind = r.send_state === 'success' ? 'success' : r.send_state === 'failed' ? 'danger' : 'muted';
        const isSel = state.selectedDashId === r.id;
        rowsHtml += `
          <tr class="task-row ${isSel ? 'selected' : ''}" data-row-id="${esc(r.id)}" data-group="${esc(r.group_key)}" data-sub="${esc(r.sub_key)}">
            <td style="padding-left:24px;font-weight:500">${esc(r.name)}</td>
            <td class="mono">${esc(r.time)}</td>
            <td>${badgeHtml(dataKind, r.data_label)}</td>
            <td>
              <label class="switch-wrap" onclick="event.stopPropagation()">
                <button type="button" class="switch ${r.auto_on ? 'on' : ''}" data-action="toggle-sub" data-group="${esc(r.group_key)}" data-sub="${esc(r.sub_key)}" aria-label="Bật tắt ${esc(r.name)}"></button>
                <span class="mono" style="font-size:11.5px;color:${r.auto_on ? 'var(--color-accent)' : 'var(--color-destructive)'}">${r.auto_on ? 'BẬT' : 'TẮT'}</span>
              </label>
            </td>
            <td>${badgeHtml(sendKind, r.send_label)}</td>
            <td>
              <div style="display:flex;align-items:center;justify-content:space-between;gap:8px">
                <span style="color:var(--color-muted-foreground);font-size:12px;overflow:hidden;text-overflow:ellipsis;max-width:280px;white-space:nowrap" title="${esc(r.detail)}">${esc(r.detail)}</span>
                <div style="display:flex;gap:4px;flex-shrink:0" onclick="event.stopPropagation()">
                  <button type="button" class="btn btn-sm btn-icon" title="Kiểm tra số liệu" aria-label="Kiểm tra số liệu" data-action="check-sub" data-group="${esc(r.group_key)}" data-sub="${esc(r.sub_key)}">${window.icon('search', 'ico ico-sm')}</button>
                  <button type="button" class="btn btn-sm btn-icon btn-info" title="Chạy gửi ngay" aria-label="Chạy gửi ngay" data-action="run-sub" data-group="${esc(r.group_key)}" data-sub="${esc(r.sub_key)}" data-name="${esc(r.name)}">${window.icon('play', 'ico ico-sm')}</button>
                  <button type="button" class="btn btn-sm btn-icon" title="Mở cấu hình chi tiết" aria-label="Mở cấu hình" data-action="open-sub" data-group="${esc(r.group_key)}" data-sub="${esc(r.sub_key)}">${window.icon('externalLink', 'ico ico-sm')}</button>
                </div>
              </div>
            </td>
          </tr>`;
      });
    });

    root.innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-label"><span>Tổng Công Việc</span>${window.icon('dashboard', 'ico ico-sm')}</div>
          <div class="kpi-value">${kpi.total_subtasks} CV</div>
          <div class="kpi-meta mono">${kpi.total_slots} khung giờ / ngày</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label"><span>Chế Độ Tự Động</span>${window.icon('clock', 'ico ico-sm')}</div>
          <div class="kpi-value" style="color:var(--color-accent)">${kpi.auto_on} / ${kpi.total_subtasks}</div>
          <div class="kpi-meta">Công việc đang bật lịch</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label"><span>Trạng Thái Số Liệu</span>${window.icon('fileSpreadsheet', 'ico ico-sm')}</div>
          <div class="kpi-value" style="color:var(--color-info)">${kpi.data_ready} / ${kpi.total_subtasks}</div>
          <div class="kpi-meta">Nguồn dữ liệu sẵn sàng</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label"><span>Kết Quả Gửi</span>${window.icon('checkCircle', 'ico ico-sm')}</div>
          <div class="kpi-value">${kpi.success} Đạt</div>
          <div class="kpi-meta">${kpi.pending_or_fail} khung chờ / lỗi</div>
        </div>
      </div>

      <div class="toolbar">
        <div class="toolbar-group">
          <div class="search-box">
            ${window.icon('search', 'ico ico-sm')}
            <input type="text" id="dash-search-input" value="${esc(state.dashSearch)}" placeholder="Tìm công việc, khung giờ, ghi chú..." />
          </div>
          <div class="pill-group" role="group" aria-label="Bộ lọc trạng thái">
            ${[['all', 'Tất cả'], ['auto_on', 'Đang BẬT'], ['auto_off', 'Đang TẮT'], ['success', 'Thành công'], ['pending', 'Chờ / Lỗi']]
              .map(([k, lbl]) => `<button type="button" class="pill-btn ${flt === k ? 'active' : ''}" data-filter="${k}">${lbl}</button>`)
              .join('')}
          </div>
        </div>
        <div class="toolbar-group">
          <button type="button" class="btn btn-sm" id="btn-dash-refresh">${window.icon('refresh', 'ico ico-sm')}<span>Làm mới</span></button>
          <button type="button" class="btn btn-sm btn-info" id="btn-dash-check-all">${window.icon('search', 'ico ico-sm')}<span>Kiểm tra số liệu nhanh (Tất cả)</span></button>
        </div>
      </div>

      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th style="width:28%">Danh sách 4 công việc &amp; mục con</th>
              <th style="width:9%">Giờ gửi</th>
              <th style="width:13%">Trạng thái số liệu</th>
              <th style="width:12%">Tự động</th>
              <th style="width:15%">Trạng thái gửi</th>
              <th>Chi tiết nguồn &amp; Thao tác nhanh</th>
            </tr>
          </thead>
          <tbody>${rowsHtml || '<tr><td colspan="6" style="text-align:center;padding:24px;color:var(--color-muted-foreground)">Không có công việc nào khớp bộ lọc.</td></tr>'}</tbody>
        </table>
      </div>
    `;

    // Bind events
    document.getElementById('dash-search-input').addEventListener('input', (e) => {
      state.dashSearch = e.target.value;
      renderDashboard(root);
      const inp = document.getElementById('dash-search-input');
      if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
    });
    root.querySelectorAll('[data-filter]').forEach((b) => {
      b.addEventListener('click', () => { state.dashFilter = b.getAttribute('data-filter'); renderDashboard(root); });
    });
    document.getElementById('btn-dash-refresh').addEventListener('click', () => refreshDashboard(true));
    document.getElementById('btn-dash-check-all').addEventListener('click', async () => {
      const res = await api().check_all_data();
      toast(res.message || 'Đang kiểm tra toàn bộ số liệu...', 'info');
    });

    root.querySelectorAll('tr.task-row').forEach((tr) => {
      tr.addEventListener('click', () => {
        state.selectedDashId = tr.getAttribute('data-row-id');
        root.querySelectorAll('tr.task-row').forEach((x) => x.classList.toggle('selected', x === tr));
      });
      tr.addEventListener('dblclick', () => {
        setPage(tr.getAttribute('data-group'), tr.getAttribute('data-sub'));
      });
    });

    root.querySelectorAll('[data-action="toggle-group"]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const g = btn.getAttribute('data-group');
        const nextVal = !btn.classList.contains('on');
        const res = await api().toggle_group_auto(g, nextVal);
        if (res.ok) {
          state.dashboard = res.dashboard;
          syncConfigAutoFromDashboard();
          renderDashboard(root);
          toast(res.message, 'success');
        } else toast(res.message, 'error');
      });
    });

    root.querySelectorAll('[data-action="toggle-sub"]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const g = btn.getAttribute('data-group');
        const s = btn.getAttribute('data-sub');
        const nextVal = !btn.classList.contains('on');
        const res = await api().toggle_subtask_auto(g, s, nextVal);
        if (res.ok) {
          state.dashboard = res.dashboard;
          syncConfigAutoFromDashboard();
          renderDashboard(root);
          toast(res.message, 'success');
        } else toast(res.message, 'error');
      });
    });

    root.querySelectorAll('[data-action="check-sub"]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const res = await api().check_task(btn.getAttribute('data-group'), btn.getAttribute('data-sub'));
        toast(res.message, res.ok ? 'info' : 'error');
      });
    });

    root.querySelectorAll('[data-action="run-sub"]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const name = btn.getAttribute('data-name');
        if (!window.confirm(`Xác nhận thực thi gửi báo cáo ngay cho:\n${name}?`)) return;
        const res = await api().run_task(btn.getAttribute('data-group'), btn.getAttribute('data-sub'));
        toast(res.message, res.ok ? 'info' : 'error');
      });
    });

    root.querySelectorAll('[data-action="open-sub"]').forEach((btn) => {
      btn.addEventListener('click', () => setPage(btn.getAttribute('data-group'), btn.getAttribute('data-sub')));
    });
  }

  function syncConfigAutoFromDashboard() {
    if (!state.config || !state.dashboard) return;
    const map = { cv1: 'email_config', cv2: 'nsmo_config', cv3: 'webform_config', cv4: 'zalo_config' };
    (state.dashboard.groups || []).forEach((g) => {
      const cfgSec = state.config[map[g.group_key]];
      if (!cfgSec) return;
      cfgSec.auto_enabled = !!g.auto_on;
      (g.rows || []).forEach((r) => {
        if (cfgSec.tasks && cfgSec.tasks[r.sub_key]) {
          cfgSec.tasks[r.sub_key].enabled = !!r.sub_enabled;
        }
      });
    });
  }

  /* ==================== CV1: EMAIL OWA ==================== */
  function renderCV1(root) {
    const ec = state.config.email_config;
    const allCv1Tabs = [
      ['bao_cao_1', '1.1 BCSX_NMD'],
      ['bao_cao_2', '1.2 SL NAM'],
      ['bao_cao_3', '1.3 VH & Bản chào giá'],
    ].filter(([k]) => ec.tasks && ec.tasks[k] && !ec.tasks[k].hidden);

    if (!allCv1Tabs.some(([k]) => k === state.subtabs.cv1) && allCv1Tabs.length > 0) {
      state.subtabs.cv1 = allCv1Tabs[0][0];
    }
    const activeKey = state.subtabs.cv1;
    const t = ec.tasks[activeKey];
    const files = t.files || [];

    root.innerHTML = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${window.icon('mail')}<span>Cấu hình chung Webmail OWA</span></div>
            <div class="card-subtitle">Hỗ trợ tự động nhận diện cả OWA Modern &amp; OWA Classic</div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động CV1</span>
            <button type="button" class="switch ${ec.auto_enabled ? 'on' : ''}" id="cv1-parent-auto"></button>
          </label>
        </div>
        <div class="form-grid-3">
          <div class="field"><label>Tài khoản OWA</label><input type="text" id="cv1-user" value="${esc(ec.owa_username)}" /></div>
          <div class="field"><label>Mật khẩu OWA</label><div class="input-row"><input type="password" id="cv1-pass" value="${esc(ec.owa_password)}" /><button type="button" class="btn btn-icon" data-toggle-pw="cv1-pass" title="Hiện mật khẩu" aria-label="Hiện/ẩn mật khẩu">${window.icon('eye')}</button></div></div>
          <div class="field" style="justify-content:flex-end;gap:8px">
            <label class="checkbox-row"><input type="checkbox" id="cv1-show-browser" ${!ec.headless ? 'checked' : ''} /><span>Hiển thị trình duyệt Chrome khi chạy</span></label>
            <label class="checkbox-row"><input type="checkbox" id="cv1-auto-send" ${ec.auto_Click_send ? 'checked' : ''} /><span>Tự động nhấn nút Gửi (bỏ tích = xem trước)</span></label>
          </div>
        </div>
      </div>

      <div class="subtabs">
        ${allCv1Tabs
          .map(([k, lbl]) => `<button type="button" class="subtab-btn ${activeKey === k ? 'active' : ''}" data-sub="${k}">${lbl}</button>`)
          .join('')}
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${esc(stripTitleParens(t.name || activeKey))}</div>
            <div class="card-subtitle">Cấu hình người nhận, tiêu đề động và nguồn file Excel đính kèm</div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động mục này</span>
            <button type="button" class="switch ${t.enabled ? 'on' : ''}" id="cv1-sub-auto"></button>
          </label>
        </div>
        <div class="form-grid">
          <div class="field"><label>Người nhận (ngăn cách dấu phẩy / chấm phẩy)</label><input type="text" id="cv1-rcps" value="${esc((t.recipients || []).join(', '))}" /></div>
          <div class="field"><label>Lịch gửi tự động (HH:MM, ngăn cách dấu phẩy)</label><input type="text" class="mono" id="cv1-times" value="${esc((t.schedule_times || []).join(', '))}" /></div>
          <div class="field full"><label>Mẫu tiêu đề Email</label><input type="text" id="cv1-subj" value="${esc(t.subject_template || '')}" /></div>
          <div class="field">
            <label>Nguồn lấy file</label>
            <select id="cv1-mode">
              <option value="google_drive" ${t.source_mode === 'google_drive' ? 'selected' : ''}>Google Drive (API / Shared Folder)</option>
              <option value="local_file" ${t.source_mode === 'local_file' ? 'selected' : ''}>Thư mục / File trên máy tính</option>
            </select>
          </div>
          <div class="field">
            <label>Mẫu tên file 1</label>
            <input type="text" class="mono" id="cv1-file1" value="${esc((files[0] && files[0].search_pattern) || '')}" />
          </div>
          ${files.length >= 2 ? `<div class="field full"><label>Mẫu tên file 2</label><input type="text" class="mono" id="cv1-file2" value="${esc(files[1].search_pattern || '')}" /></div>` : ''}
          <div class="field full">
            <label>URL Thư mục Google Drive</label>
            <div class="input-row">
              <input type="text" id="cv1-folder" value="${esc(t.google_drive_folder_url || '')}" />
              <button type="button" class="btn btn-sm" id="cv1-apply-folder">Áp dụng chung cho CV1</button>
            </div>
          </div>
          <div class="field full">
            <label>Đường dẫn thư mục / file cục bộ</label>
            <div class="input-row">
              <input type="text" id="cv1-local" value="${esc(t.local_file_path || '')}" />
              <button type="button" class="btn btn-sm" id="cv1-browse-local">${window.icon('folder', 'ico ico-sm')}<span>Chọn thư mục</span></button>
            </div>
          </div>
        </div>
        <div style="display:flex;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--color-border)">
          <button type="button" class="btn btn-info" id="cv1-btn-check">${window.icon('search', 'ico ico-sm')}<span>Kiểm tra &amp; tải thử file</span></button>
          <button type="button" class="btn btn-primary" id="cv1-btn-send">${window.icon('play', 'ico ico-sm')}<span>Gửi Email ngay</span></button>
        </div>
      </div>
    `;

    root.querySelectorAll('[data-sub]').forEach((b) => b.addEventListener('click', () => {
      collectCV1();
      state.subtabs.cv1 = b.getAttribute('data-sub');
      renderCV1(root);
    }));

    const collectCV1 = () => {
      ec.owa_username = document.getElementById('cv1-user').value.trim();
      ec.owa_password = document.getElementById('cv1-pass').value.trim();
      ec.headless = !document.getElementById('cv1-show-browser').checked;
      ec.auto_Click_send = document.getElementById('cv1-auto-send').checked;
      t.recipients = document.getElementById('cv1-rcps').value.split(/[;,]+/).map((s) => s.trim()).filter(Boolean);
      t.schedule_times = document.getElementById('cv1-times').value.split(',').map((s) => s.trim()).filter(Boolean);
      t.subject_template = document.getElementById('cv1-subj').value.trim();
      t.source_mode = document.getElementById('cv1-mode').value;
      t.google_drive_folder_url = document.getElementById('cv1-folder').value.trim();
      t.local_file_path = document.getElementById('cv1-local').value.trim();
      if (t.files && t.files[0]) t.files[0].search_pattern = document.getElementById('cv1-file1').value.trim();
      const f2 = document.getElementById('cv1-file2');
      if (f2 && t.files && t.files[1]) t.files[1].search_pattern = f2.value.trim();
    };
    window._collectCurrentPage = collectCV1;

    document.getElementById('cv1-parent-auto').addEventListener('click', (e) => {
      ec.auto_enabled = !ec.auto_enabled;
      e.currentTarget.classList.toggle('on', ec.auto_enabled);
      saveAllConfig(true);
    });
    document.getElementById('cv1-sub-auto').addEventListener('click', (e) => {
      t.enabled = !t.enabled;
      if (t.enabled && !ec.auto_enabled) ec.auto_enabled = true;
      e.currentTarget.classList.toggle('on', t.enabled);
      document.getElementById('cv1-parent-auto').classList.toggle('on', ec.auto_enabled);
      saveAllConfig(true);
    });
    document.getElementById('cv1-apply-folder').addEventListener('click', () => {
      const url = document.getElementById('cv1-folder').value.trim();
      Object.values(ec.tasks).forEach((x) => { x.google_drive_folder_url = url; });
      toast('Đã áp dụng URL thư mục Drive cho cả 3 báo cáo Email.', 'success');
    });
    document.getElementById('cv1-browse-local').addEventListener('click', async () => {
      const r = await api().browse_path('folder');
      if (r.ok && r.path) document.getElementById('cv1-local').value = r.path;
    });
    document.getElementById('cv1-btn-check').addEventListener('click', async () => {
      collectCV1(); await saveAllConfig(true);
      const r = await api().check_task('cv1', activeKey);
      toast(r.message, r.ok ? 'info' : 'error');
    });
    document.getElementById('cv1-btn-send').addEventListener('click', async () => {
      collectCV1(); await saveAllConfig(true);
      if (!window.confirm(`Chạy gửi ngay ${t.name}?`)) return;
      const r = await api().run_task('cv1', activeKey);
      toast(r.message, r.ok ? 'info' : 'error');
    });
  }

  /* ==================== CV2: NSMO UPLOAD ==================== */
  function renderCV2(root) {
    const nc = state.config.nsmo_config;
    const activeKey = state.subtabs.cv2;
    const t = nc.tasks[activeKey];

    root.innerHTML = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${window.icon('globe')}<span>Cấu hình chung Cổng NSMO</span></div>
            <div class="card-subtitle">Tích hợp tự động fallback DNS IP 113.20.126.82 và bù ô B61/B62 Trạm điện</div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động CV2</span>
            <button type="button" class="switch ${nc.auto_enabled ? 'on' : ''}" id="cv2-parent-auto"></button>
          </label>
        </div>
        <div class="form-grid-3">
          <div class="field"><label>Tài khoản NSMO</label><input type="text" id="cv2-user" value="${esc(nc.username)}" /></div>
          <div class="field"><label>Mật khẩu NSMO</label><div class="input-row"><input type="password" id="cv2-pass" value="${esc(nc.password)}" /><button type="button" class="btn btn-icon" data-toggle-pw="cv2-pass" title="Hiện mật khẩu" aria-label="Hiện/ẩn mật khẩu">${window.icon('eye')}</button></div></div>
          <div class="field"><label>Chờ tải trang sau khi chọn đơn vị (giây)</label><input type="number" id="cv2-wait" min="5" max="60" value="${esc(nc.wait_after_select_seconds || 15)}" /></div>
          <div class="field full" style="flex-direction:row;gap:20px;flex-wrap:wrap">
            <label class="checkbox-row"><input type="checkbox" id="cv2-show-browser" ${!nc.headless ? 'checked' : ''} /><span>Hiển thị trình duyệt Chrome khi chạy</span></label>
            <label class="checkbox-row"><input type="checkbox" id="cv2-auto-pub" ${nc.auto_Click_publish ? 'checked' : ''} /><span>Tự động nhấn Công bố / Đồng ý (bỏ tích = chỉ xem trước)</span></label>
          </div>
        </div>
      </div>

      <div class="subtabs">
        ${[['thuy_van', '2.1 Thông tin thủy văn'], ['nha_may_dien', '2.2 BCSX Nhà máy điện'], ['tram_dien', '2.3 BCSX Trạm điện']]
          .map(([k, lbl]) => `<button type="button" class="subtab-btn ${activeKey === k ? 'active' : ''}" data-sub="${k}">${lbl}</button>`)
          .join('')}
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${esc(stripTitleParens(t.name || activeKey))}</div>
            <div class="card-subtitle">URL đích: <span class="mono">${esc(t.target_url || '')}</span></div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động mục này</span>
            <button type="button" class="switch ${t.enabled ? 'on' : ''}" id="cv2-sub-auto"></button>
          </label>
        </div>
        <div class="form-grid">
          <div class="field"><label>Tên đơn vị trên web NSMO</label><input type="text" id="cv2-unit" value="${esc(t.unit_name || '')}" /></div>
          <div class="field"><label>Lịch chạy tự động (HH:MM)</label><input type="text" class="mono" id="cv2-times" value="${esc((t.schedule_times || []).join(', '))}" /></div>
          <div class="field"><label>Tên file cần tìm (hỗ trợ {yyyy-mm-dd})</label><input type="text" class="mono" id="cv2-search" value="${esc(t.drive_search_name || '')}" /></div>
          <div class="field">
            <label>Nguồn dữ liệu</label>
            <select id="cv2-mode">
              <option value="google_drive" ${t.source_mode === 'google_drive' ? 'selected' : ''}>Google Drive</option>
              <option value="local_file" ${t.source_mode === 'local_file' ? 'selected' : ''}>Thư mục / File cục bộ</option>
            </select>
          </div>
          <div class="field full"><label>URL Thư mục Google Drive</label><input type="text" id="cv2-folder" value="${esc(t.google_drive_folder_url || '')}" /></div>
          <div class="field full">
            <label>Đường dẫn thư mục / file cục bộ</label>
            <div class="input-row">
              <input type="text" id="cv2-local" value="${esc(t.local_file_path || '')}" />
              <button type="button" class="btn btn-sm" id="cv2-browse">${window.icon('folder', 'ico ico-sm')}<span>Chọn thư mục</span></button>
            </div>
          </div>
        </div>
        <div style="display:flex;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--color-border)">
          <button type="button" class="btn btn-info" id="cv2-btn-check">${window.icon('search', 'ico ico-sm')}<span>Kiểm tra số liệu file Excel</span></button>
          <button type="button" class="btn btn-primary" id="cv2-btn-run">${window.icon('upload', 'ico ico-sm')}<span>Upload lên NSMO ngay</span></button>
        </div>
      </div>
    `;

    const collectCV2 = () => {
      nc.username = document.getElementById('cv2-user').value.trim();
      nc.password = document.getElementById('cv2-pass').value.trim();
      nc.wait_after_select_seconds = parseInt(document.getElementById('cv2-wait').value, 10) || 15;
      nc.headless = !document.getElementById('cv2-show-browser').checked;
      nc.auto_Click_publish = document.getElementById('cv2-auto-pub').checked;
      t.unit_name = document.getElementById('cv2-unit').value.trim();
      t.schedule_times = document.getElementById('cv2-times').value.split(',').map((s) => s.trim()).filter(Boolean);
      t.drive_search_name = document.getElementById('cv2-search').value.trim();
      t.file_name_pattern = t.drive_search_name + '.xlsx';
      t.source_mode = document.getElementById('cv2-mode').value;
      t.google_drive_folder_url = document.getElementById('cv2-folder').value.trim();
      t.local_file_path = document.getElementById('cv2-local').value.trim();
    };
    window._collectCurrentPage = collectCV2;

    root.querySelectorAll('[data-sub]').forEach((b) => b.addEventListener('click', () => {
      collectCV2(); state.subtabs.cv2 = b.getAttribute('data-sub'); renderCV2(root);
    }));
    document.getElementById('cv2-parent-auto').addEventListener('click', (e) => {
      nc.auto_enabled = !nc.auto_enabled; e.currentTarget.classList.toggle('on', nc.auto_enabled); saveAllConfig(true);
    });
    document.getElementById('cv2-sub-auto').addEventListener('click', (e) => {
      t.enabled = !t.enabled; if (t.enabled && !nc.auto_enabled) nc.auto_enabled = true;
      e.currentTarget.classList.toggle('on', t.enabled); document.getElementById('cv2-parent-auto').classList.toggle('on', nc.auto_enabled);
      saveAllConfig(true);
    });
    document.getElementById('cv2-browse').addEventListener('click', async () => {
      const r = await api().browse_path('folder'); if (r.ok && r.path) document.getElementById('cv2-local').value = r.path;
    });
    document.getElementById('cv2-btn-check').addEventListener('click', async () => {
      collectCV2(); await saveAllConfig(true);
      const r = await api().check_task('cv2', activeKey); toast(r.message, r.ok ? 'info' : 'error');
    });
    document.getElementById('cv2-btn-run').addEventListener('click', async () => {
      collectCV2(); await saveAllConfig(true);
      if (!window.confirm(`Thực thi upload NSMO ngay cho ${t.name}?`)) return;
      const r = await api().run_task('cv2', activeKey); toast(r.message, r.ok ? 'info' : 'error');
    });
  }

  /* ==================== CV3: 3 WEB FORMS (ĐÃ XÓA 3.4) ==================== */
  function renderCV3(root) {
    const wc = state.config.webform_config;
    const validKeys = ['cv3_1', 'cv3_2', 'cv3_3'];
    if (!validKeys.includes(state.subtabs.cv3)) state.subtabs.cv3 = 'cv3_1';
    const activeKey = state.subtabs.cv3;
    const t = wc.tasks[activeKey];

    const timeOptions = activeKey === 'cv3_1'
      ? ['Tự động (HH:00)', '01:00', '07:00', '13:00', '19:00']
      : ['Tự động (01/07/13/19h)', '01:00', '07:00', '13:00', '19:00'];

    root.innerHTML = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${window.icon('fileText')}<span>Cấu hình chung Điền 3 Web Form Thủy Văn</span></div>
            <div class="card-subtitle">Hồ thủy điện BCT (3.1), CSDL Thủy điện VN (3.2) và PMIS QLKT VNPD (3.3)</div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động CV3</span>
            <button type="button" class="switch ${wc.auto_enabled ? 'on' : ''}" id="cv3-parent-auto"></button>
          </label>
        </div>
        <div style="display:flex;gap:20px;flex-wrap:wrap">
          <label class="checkbox-row"><input type="checkbox" id="cv3-show-browser" ${!wc.headless ? 'checked' : ''} /><span>Hiển thị trình duyệt Chrome khi điền form</span></label>
          <label class="checkbox-row"><input type="checkbox" id="cv3-auto-submit" ${wc.auto_submit ? 'checked' : ''} /><span>Tự động nhấn Đồng ý / Lưu sau khi điền đủ số liệu</span></label>
        </div>
      </div>

      <div class="subtabs">
        ${[['cv3_1', '3.1 Hồ thủy điện BCT'], ['cv3_2', '3.2 CSDL Thủy điện VN'], ['cv3_3', '3.3 PMIS - QLKT VNPD']]
          .map(([k, lbl]) => `<button type="button" class="subtab-btn ${activeKey === k ? 'active' : ''}" data-sub="${k}">${lbl}</button>`)
          .join('')}
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${esc(stripTitleParens(t.name || activeKey))}</div>
            <div class="card-subtitle">Cổng: <span class="mono">${esc(t.monitoring_url || '')}</span></div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động mục này</span>
            <button type="button" class="switch ${t.enabled ? 'on' : ''}" id="cv3-sub-auto"></button>
          </label>
        </div>
        <div class="form-grid">
          <div class="field"><label>Tài khoản đăng nhập</label><input type="text" id="cv3-user" value="${esc(t.username || '')}" /></div>
          <div class="field"><label>Mật khẩu</label><div class="input-row"><input type="password" id="cv3-pass" value="${esc(t.password || '')}" /><button type="button" class="btn btn-icon" data-toggle-pw="cv3-pass" title="Hiện mật khẩu" aria-label="Hiện/ẩn mật khẩu">${window.icon('eye')}</button></div></div>
          <div class="field"><label>Tên hồ chứa</label><input type="text" id="cv3-res" value="${esc(t.reservoir_name || '')}" /></div>
          ${activeKey === 'cv3_3' ? `<div class="field"><label>Phân hệ PMIS</label><input type="text" id="cv3-subsys" value="${esc(t.subsystem_name || 'Quản lý sản xuất điện')}" /></div>` : ''}
          <div class="field"><label>Giờ đo khi chạy thử</label>
            <select id="cv3-testtime">
              ${timeOptions.map((o) => `<option value="${esc(o)}" ${(t.test_measurement_time || '') === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}
            </select>
          </div>
          <div class="field"><label>Lịch chạy tự động (HH:MM)</label><input type="text" class="mono" id="cv3-times" value="${esc((t.schedule_times || []).join(', '))}" /></div>
          <div class="field"><label>Tên file tìm trên Drive / máy tính</label><input type="text" class="mono" id="cv3-fname" value="${esc(t.drive_search_name || '')}" /></div>
          <div class="field"><label>Tên Sheet nguồn</label><input type="text" class="mono" id="cv3-sheet" value="${esc(t.sheet_name || '')}" /></div>
          <div class="field">
            <label>Nguồn dữ liệu</label>
            <select id="cv3-mode">
              <option value="google_drive" ${t.source_mode === 'google_drive' ? 'selected' : ''}>Google Drive</option>
              <option value="local_file" ${t.source_mode === 'local_file' ? 'selected' : ''}>Thư mục / File cục bộ</option>
            </select>
          </div>
          <div class="field full"><label>URL Thư mục Google Drive</label><input type="text" id="cv3-folder" value="${esc(t.google_drive_folder_url || '')}" /></div>
          <div class="field full">
            <label>Đường dẫn cục bộ</label>
            <div class="input-row">
              <input type="text" id="cv3-local" value="${esc(t.local_file_path || '')}" />
              <button type="button" class="btn btn-sm" id="cv3-browse">${window.icon('folder', 'ico ico-sm')}<span>Chọn thư mục</span></button>
            </div>
          </div>
        </div>
        <div style="display:flex;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--color-border)">
          <button type="button" class="btn btn-info" id="cv3-btn-check">${window.icon('search', 'ico ico-sm')}<span>Kiểm tra chỉ tiêu thủy văn</span></button>
          <button type="button" class="btn btn-primary" id="cv3-btn-run">${window.icon('play', 'ico ico-sm')}<span>Điền Web Form ngay</span></button>
        </div>
      </div>
    `;

    const collectCV3 = () => {
      wc.headless = !document.getElementById('cv3-show-browser').checked;
      wc.auto_submit = document.getElementById('cv3-auto-submit').checked;
      t.headless = wc.headless;
      t.auto_submit = wc.auto_submit;
      t.username = document.getElementById('cv3-user').value.trim();
      t.password = document.getElementById('cv3-pass').value.trim();
      t.reservoir_name = document.getElementById('cv3-res').value.trim();
      const subsys = document.getElementById('cv3-subsys');
      if (subsys) t.subsystem_name = subsys.value.trim();
      t.test_measurement_time = document.getElementById('cv3-testtime').value;
      t.schedule_times = document.getElementById('cv3-times').value.split(',').map((s) => s.trim()).filter(Boolean);
      t.drive_search_name = document.getElementById('cv3-fname').value.trim();
      t.sheet_name = document.getElementById('cv3-sheet').value.trim();
      t.source_mode = document.getElementById('cv3-mode').value;
      t.google_drive_folder_url = document.getElementById('cv3-folder').value.trim();
      t.local_file_path = document.getElementById('cv3-local').value.trim();
    };
    window._collectCurrentPage = collectCV3;

    root.querySelectorAll('[data-sub]').forEach((b) => b.addEventListener('click', () => {
      collectCV3(); state.subtabs.cv3 = b.getAttribute('data-sub'); renderCV3(root);
    }));
    document.getElementById('cv3-parent-auto').addEventListener('click', (e) => {
      wc.auto_enabled = !wc.auto_enabled; e.currentTarget.classList.toggle('on', wc.auto_enabled); saveAllConfig(true);
    });
    document.getElementById('cv3-sub-auto').addEventListener('click', (e) => {
      t.enabled = !t.enabled; if (t.enabled && !wc.auto_enabled) wc.auto_enabled = true;
      e.currentTarget.classList.toggle('on', t.enabled); document.getElementById('cv3-parent-auto').classList.toggle('on', wc.auto_enabled);
      saveAllConfig(true);
    });
    document.getElementById('cv3-browse').addEventListener('click', async () => {
      const r = await api().browse_path('folder'); if (r.ok && r.path) document.getElementById('cv3-local').value = r.path;
    });
    document.getElementById('cv3-btn-check').addEventListener('click', async () => {
      collectCV3(); await saveAllConfig(true);
      const r = await api().check_task('cv3', activeKey); toast(r.message, r.ok ? 'info' : 'error');
    });
    document.getElementById('cv3-btn-run').addEventListener('click', async () => {
      collectCV3(); await saveAllConfig(true);
      if (!window.confirm(`Thực thi điền Web Form ngay cho ${t.name}?`)) return;
      const r = await api().run_task('cv3', activeKey); toast(r.message, r.ok ? 'info' : 'error');
    });
  }

  /* ==================== CV4: ZALO (4.1, 4.2 & MỚI 4.3) ==================== */
  function renderCV4(root) {
    _clearCv4ManualSaveTimer();
    _cv4FlushPending = null;

    const zc = state.config.zalo_config;
    const activeKey = state.subtabs.cv4;
    const t = zc.tasks[activeKey];
    const is43 = activeKey === 'chot_cong_to';
    const preview = state.zaloPreviews[activeKey] || '';

    let subBody = '';
    if (is43) {
      subBody = `
        <div class="notice-strip">
          ${window.icon('fileSpreadsheet', 'ico ico-sm')}
          <span><strong>Công việc 4.3:</strong> Tự động xuất Google Sheet sang file <code>.xlsx</code> giữ nguyên tên file gốc trên Google Drive, đính kèm và gửi qua Zalo với ngày chốt cố định là <strong>Hôm qua (dd-1/mm/yyyy)</strong>.</span>
        </div>
        <div class="form-grid">
          <div class="field"><label>Lịch gửi tự động (mặc định 00:05 đầu ngày)</label><input type="text" class="mono" id="cv4-times" value="${esc((t.schedule_times || ['00:05']).join(', '))}" /></div>
          <div class="field">
            <label>Nguồn file Excel</label>
            <select id="cv43-mode">
              <option value="google_drive" ${(t.source_mode || 'google_drive') === 'google_drive' ? 'selected' : ''}>Google Sheet trên Google Drive (tự xuất .xlsx)</option>
              <option value="local_file" ${t.source_mode === 'local_file' ? 'selected' : ''}>File Excel cục bộ trên máy tính</option>
            </select>
          </div>
          <div class="field full"><label>Người nhận / Nhóm Zalo (ngăn cách dấu chấm phẩy ;)</label><input type="text" id="cv4-rcps" value="${esc(t.recipient_name || (t.recipients || []).join('; '))}" /></div>
          <div class="field full"><label>Google Sheet ID hoặc URL (mặc định 1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU)</label><input type="text" class="mono" id="cv43-sheetid" value="${esc(t.google_sheet_id || t.google_drive_url || '1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU')}" /></div>
          <div class="field full">
            <label>File Excel cục bộ (chỉ dùng khi chọn nguồn cục bộ)</label>
            <div class="input-row">
              <input type="text" id="cv43-local" value="${esc(t.local_file_path || '')}" />
              <button type="button" class="btn btn-sm" id="cv43-browse">${window.icon('folder', 'ico ico-sm')}<span>Chọn file .xlsx</span></button>
            </div>
          </div>
          <div class="field full">
            <label>Nội dung tin nhắn đi kèm (biến <code>{dd/mm/yyyy_yesterday}</code> tự động lấy ngày hôm qua)</label>
            <textarea id="cv4-tpl">${esc(t.message_template || 'Kính gửi anh sản lượng chốt công tơ cuối ngày {dd/mm/yyyy_yesterday}')}</textarea>
          </div>
        </div>
      `;
    } else {
      const cellDefs = ZALO_SLOT_CELLS[activeKey] || [];
      const manualCells = t.manual_cells || {};
      const visibleCodes = Array.isArray(t.visible_manual_cells) && t.visible_manual_cells.length
        ? t.visible_manual_cells
        : (activeKey === 'khung_0730' ? ['D3', 'O3', 'P3'] : ['B10', 'C10', 'H10', 'I10']);

      const cellsHtml = visibleCodes.map((code) => {
        const def = cellDefs.find((x) => x[0] === code);
        const label = def ? def[1] : `Ô ${code}`;
        return `
          <div class="manual-cell-item">
            <div style="display:flex;align-items:center;justify-content:space-between">
              <label style="font-size:11.5px;font-weight:600;color:var(--color-muted-foreground)">${esc(label)}</label>
              <button type="button" class="btn btn-sm btn-icon" style="padding:2px 5px;min-width:22px;min-height:22px" data-remove-cell="${esc(code)}" title="Ẩn ô ${esc(code)}">${window.icon('trash', 'ico ico-sm')}</button>
            </div>
            <input type="text" data-cell-input="${esc(code)}" value="${esc(manualCells[code] || '')}" placeholder="Để trống = đọc từ Sheet" />
          </div>`;
      }).join('');

      subBody = `
        <div class="form-grid">
          <div class="field"><label>Lịch gửi tự động (HH:MM)</label><input type="text" class="mono" id="cv4-times" value="${esc((t.schedule_times || []).join(', '))}" /></div>
          <div class="field"><label>Người nhận / Nhóm Zalo (ngăn cách dấu chấm phẩy ;)</label><input type="text" id="cv4-rcps" value="${esc(t.recipient_name || (t.recipients || []).join('; '))}" /></div>
          <div class="field full">
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;flex-wrap:wrap;gap:6px">
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
                <label style="margin:0">Giá trị nhập tay ghi đè ô Sheet (để trống = lấy tự động từ Google Sheet)</label>
                <span id="cv4-manual-save-status" style="font-size:11.5px;font-weight:600;color:var(--color-muted-foreground)">Tự động lưu tức thì</span>
              </div>
              <div style="display:flex;gap:6px;align-items:center">
                <select id="cv4-add-cell-sel" style="width:190px;padding:4px 8px;font-size:12px">
                  <option value="">+ Thêm ô nhập tay...</option>
                  ${cellDefs.filter((x) => !visibleCodes.includes(x[0])).map(([c, l]) => `<option value="${esc(c)}">${esc(l)}</option>`).join('')}
                </select>
                <button type="button" class="btn btn-sm" id="cv4-clear-manual">Xóa giá trị nhập tay</button>
              </div>
            </div>
            <div class="manual-cells-grid">${cellsHtml}</div>
          </div>
          <div class="field full">
            <label>Mẫu tin nhắn báo cáo</label>
            <textarea id="cv4-tpl">${esc(t.message_template || '')}</textarea>
          </div>
        </div>
      `;
    }

    root.innerHTML = `
      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${window.icon('messageSquare')}<span>Cấu hình chung Công việc 4 — Zalo PC</span></div>
            <div class="card-subtitle">Gửi tin nhắn và file Excel trực tiếp qua ứng dụng Zalo PC cài trên Windows</div>
          </div>
          <div style="display:flex;align-items:center;gap:12px">
            <span class="badge badge-info">Zalo PC (Zalo.exe)</span>
            <label class="switch-wrap">
              <span style="font-size:12px;font-weight:600">Tự động CV4</span>
              <button type="button" class="switch ${zc.auto_enabled ? 'on' : ''}" id="cv4-parent-auto"></button>
            </label>
          </div>
        </div>
        <div class="form-grid-3">
          <div class="field">
            <label>Đường dẫn Zalo.exe (để trống = tự động dò trên máy)</label>
            <div class="input-row">
              <input type="text" class="mono" id="cv4-zalo-exe" value="${esc(zc.zalo_pc_path || '')}" placeholder="Tự động dò Zalo.exe..." />
              <button type="button" class="btn btn-sm" id="cv4-browse-exe">${window.icon('folder', 'ico ico-sm')}</button>
            </div>
          </div>
          <div class="field"><label>URL Google Sheet nguồn (dùng cho 4.1 &amp; 4.2)</label><input type="text" id="cv4-sheet-url" value="${esc(zc.google_drive_url || '')}" /></div>
          <div class="field"><label>Tên Sheet (4.1 &amp; 4.2)</label><input type="text" class="mono" id="cv4-sheet-name" value="${esc(zc.sheet_name || 'data')}" /></div>
          <div class="field full" style="flex-direction:row;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px">
            <label class="checkbox-row"><input type="checkbox" id="cv4-auto-send" ${zc.auto_send ? 'checked' : ''} /><span>Tự động nhấn Enter gửi tin trên Zalo PC (bỏ tích = chỉ dán xem trước)</span></label>
          </div>
        </div>
      </div>

      <div class="subtabs">
        ${[['khung_0730', '4.1 Báo cáo sáng'], ['khung_1630', '4.2 Báo cáo chiều'], ['chot_cong_to', '4.3 Chốt công tơ gửi Đại Ninh']]
          .map(([k, lbl]) => `<button type="button" class="subtab-btn ${activeKey === k ? 'active' : ''}" data-sub="${k}">${lbl}</button>`)
          .join('')}
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <div class="card-title">${esc(stripTitleParens(t.name || activeKey))}</div>
            <div class="card-subtitle">${is43 ? 'Xuất Excel từ Google Sheet ID giữ tên gốc + gửi kèm nội dung chốt công tơ ngày hôm qua' : 'Đọc số liệu thủy văn / sản lượng từ Sheet và suy luận trạng thái tổ máy'}</div>
          </div>
          <label class="switch-wrap">
            <span style="font-size:12px;font-weight:600">Tự động mục này</span>
            <button type="button" class="switch ${t.enabled ? 'on' : ''}" id="cv4-sub-auto"></button>
          </label>
        </div>

        ${subBody}

        ${preview ? `<div class="field full" style="margin-top:12px"><label>Xem trước kết quả kiểm tra gần nhất</label><div class="preview-box">${esc(preview)}</div></div>` : ''}

        <div style="display:flex;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--color-border);flex-wrap:wrap">
          <button type="button" class="btn btn-info" id="cv4-btn-check">${window.icon('search', 'ico ico-sm')}<span>${is43 ? 'Tải & Kiểm tra file Excel + Tin nhắn' : 'Đọc Sheet & Tạo tin nhắn xem trước'}</span></button>
          <button type="button" class="btn btn-primary" id="cv4-btn-send">${window.icon('play', 'ico ico-sm')}<span>${is43 ? 'Gửi file Excel qua Zalo ngay' : 'Gửi báo cáo Zalo ngay'}</span></button>
        </div>
      </div>
    `;

    const collectCV4 = () => {
      zc.send_method = 'zalo_pc';
      zc.zalo_pc_path = document.getElementById('cv4-zalo-exe').value.trim();
      zc.google_drive_url = document.getElementById('cv4-sheet-url').value.trim();
      zc.sheet_name = document.getElementById('cv4-sheet-name').value.trim();
      zc.auto_send = document.getElementById('cv4-auto-send').checked;
      t.schedule_times = document.getElementById('cv4-times').value.split(',').map((s) => s.trim()).filter(Boolean);
      const rawRcp = document.getElementById('cv4-rcps').value.trim();
      const rcps = rawRcp.split(/[;,\n]+/).map((s) => s.trim()).filter(Boolean);
      t.recipients = rcps.length ? rcps : ['My Documents'];
      t.recipient_name = t.recipients.join('; ');
      t.message_template = document.getElementById('cv4-tpl').value.trim();

      if (is43) {
        t.task_type = 'excel_file';
        t.source_mode = document.getElementById('cv43-mode').value;
        const sid = document.getElementById('cv43-sheetid').value.trim();
        t.google_sheet_id = sid;
        t.google_drive_url = sid.startsWith('http') ? sid : `https://docs.google.com/spreadsheets/d/${sid}/edit`;
        t.local_file_path = document.getElementById('cv43-local').value.trim();
      } else {
        const mc = {};
        const vis = [];
        root.querySelectorAll('[data-cell-input]').forEach((inp) => {
          const code = inp.getAttribute('data-cell-input');
          vis.push(code);
          const v = inp.value.trim();
          if (v !== '') mc[code] = v;
        });
        t.manual_cells = mc;
        t.visible_manual_cells = vis;
        if (activeKey === 'khung_0730') {
          t.manual_d3 = mc.D3 || '';
          t.default_shift_staff = mc.O3 || '';
          t.default_equipment_status = mc.P3 || 'bình thường';
        } else {
          t.manual_b10 = mc.B10 || '';
          t.manual_c10 = mc.C10 || '';
          t.default_shift_staff = mc.H10 || '';
          t.default_equipment_status = mc.I10 || 'Bình thường';
        }
      }
    };
    window._collectCurrentPage = collectCV4;

    const setManualSaveStatus = (text, color) => {
      const el = document.getElementById('cv4-manual-save-status');
      if (el && state.page === 'cv4' && state.subtabs.cv4 === activeKey) {
        el.textContent = text;
        el.style.color = color || 'var(--color-muted-foreground)';
      }
    };

    const persistManualCellsNow = async () => {
      if (is43 || !api() || typeof api().save_cv4_manual_cells !== 'function') return;
      _clearCv4ManualSaveTimer();
      collectCV4();
      const snapKey = activeKey;
      const snapMc = { ...(t.manual_cells || {}) };
      const snapVis = Array.isArray(t.visible_manual_cells) ? [...t.visible_manual_cells] : [];
      const seq = ++_cv4SaveSeq;
      setManualSaveStatus('Đang tự lưu...', 'var(--color-muted-foreground)');
      try {
        const res = await api().save_cv4_manual_cells(snapKey, snapMc, snapVis);
        if (seq !== _cv4SaveSeq) return;
        if (res && res.ok) {
          setManualSaveStatus(`✓ Đã tự lưu ${res.saved_at || ''}`.trim(), 'var(--color-primary)');
        } else {
          setManualSaveStatus(`Lỗi lưu: ${(res && res.message) || 'Không rõ'}`, 'var(--color-destructive)');
        }
      } catch (err) {
        if (seq !== _cv4SaveSeq) return;
        setManualSaveStatus('Lỗi tự lưu cấu hình', 'var(--color-destructive)');
      }
    };

    const scheduleManualCellsSave = () => {
      if (is43) return;
      collectCV4();
      setManualSaveStatus('Đang tự lưu...', 'var(--color-muted-foreground)');
      _clearCv4ManualSaveTimer();
      _cv4ManualSaveTimer = setTimeout(() => {
        _cv4ManualSaveTimer = null;
        persistManualCellsNow();
      }, 300);
    };

    if (!is43) {
      _cv4FlushPending = () => {
        if (_cv4ManualSaveTimer !== null) {
          _clearCv4ManualSaveTimer();
          persistManualCellsNow();
        }
      };
    }

    root.querySelectorAll('[data-sub]').forEach((b) => b.addEventListener('click', () => {
      if (_cv4FlushPending) _cv4FlushPending();
      collectCV4(); state.subtabs.cv4 = b.getAttribute('data-sub'); renderCV4(root);
    }));
    document.getElementById('cv4-parent-auto').addEventListener('click', (e) => {
      _clearCv4ManualSaveTimer();
      zc.auto_enabled = !zc.auto_enabled; e.currentTarget.classList.toggle('on', zc.auto_enabled); saveAllConfig(true);
    });
    document.getElementById('cv4-sub-auto').addEventListener('click', (e) => {
      _clearCv4ManualSaveTimer();
      t.enabled = !t.enabled; if (t.enabled && !zc.auto_enabled) zc.auto_enabled = true;
      e.currentTarget.classList.toggle('on', t.enabled); document.getElementById('cv4-parent-auto').classList.toggle('on', zc.auto_enabled);
      saveAllConfig(true);
    });
    document.getElementById('cv4-browse-exe').addEventListener('click', async () => {
      const r = await api().browse_path('exe'); if (r.ok && r.path) document.getElementById('cv4-zalo-exe').value = r.path;
    });

    if (is43) {
      document.getElementById('cv43-browse').addEventListener('click', async () => {
        const r = await api().browse_path('excel'); if (r.ok && r.path) document.getElementById('cv43-local').value = r.path;
      });
    } else {
      root.querySelectorAll('[data-cell-input]').forEach((inp) => {
        inp.addEventListener('input', scheduleManualCellsSave);
        inp.addEventListener('change', () => { persistManualCellsNow(); });
        inp.addEventListener('blur', () => {
          if (_cv4ManualSaveTimer !== null) persistManualCellsNow();
        });
      });

      const addSel = document.getElementById('cv4-add-cell-sel');
      if (addSel) addSel.addEventListener('change', () => {
        const code = addSel.value;
        if (!code) return;
        collectCV4();
        if (!t.visible_manual_cells.includes(code)) t.visible_manual_cells.push(code);
        persistManualCellsNow();
        renderCV4(root);
      });
      root.querySelectorAll('[data-remove-cell]').forEach((btn) => btn.addEventListener('click', () => {
        const code = btn.getAttribute('data-remove-cell');
        collectCV4();
        t.visible_manual_cells = (t.visible_manual_cells || []).filter((x) => x !== code);
        if (t.manual_cells) delete t.manual_cells[code];
        persistManualCellsNow();
        renderCV4(root);
      }));
      const clrBtn = document.getElementById('cv4-clear-manual');
      if (clrBtn) clrBtn.addEventListener('click', () => {
        collectCV4();
        t.manual_cells = {};
        root.querySelectorAll('[data-cell-input]').forEach((inp) => { inp.value = ''; });
        persistManualCellsNow();
        renderCV4(root);
      });
    }

    document.getElementById('cv4-btn-check').addEventListener('click', async () => {
      _clearCv4ManualSaveTimer();
      collectCV4(); await saveAllConfig(true);
      const r = await api().check_task('cv4', activeKey);
      toast(r.message, r.ok ? 'info' : 'error');
      setTimeout(async () => {
        const pv = await api().get_zalo_preview(activeKey);
        if (pv && pv.ok && pv.preview) {
          state.zaloPreviews[activeKey] = pv.preview;
          if (state.page === 'cv4' && state.subtabs.cv4 === activeKey) renderCV4(document.getElementById('workspace-root'));
        }
      }, 2200);
    });
    document.getElementById('cv4-btn-send').addEventListener('click', async () => {
      _clearCv4ManualSaveTimer();
      collectCV4(); await saveAllConfig(true);
      if (!window.confirm(`Xác nhận gửi báo cáo Zalo ngay cho ${t.name}?`)) return;
      const r = await api().run_task('cv4', activeKey);
      toast(r.message, r.ok ? 'info' : 'error');
    });
  }

  /* ==================== TAB 5: QUẢN TRỊ HỆ THỐNG (2 VAI TRÒ ADMIN & OPERATER) ==================== */
  function renderAdmin(root) {
    const appSet = state.config.app_settings || {};
    const admin = isAdmin();
    const cs = state.credsStatus || {};

    window._collectCurrentPage = () => {};

    root.innerHTML = `
      ${!admin ? `<div class="notice-strip warn">${window.icon('lock', 'ico ico-sm')}<span>Bạn đang đăng nhập bằng tài khoản <strong>Operater</strong>. Các mục Quản lý tài khoản, Khóa Google Drive API và Hành vi ứng dụng chỉ dành cho <strong>Admin</strong>.</span></div>` : ''}

      <div class="admin-grid">
        <div>
          <!-- CARD 1: TÀI KHOẢN & PHÂN QUYỀN 2 VAI TRÒ -->
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">${window.icon('shield')}<span>Phiên Đăng Nhập &amp; Phân Quyền (Admin / Operater)</span></div>
                <div class="card-subtitle">Mật khẩu mã hóa PBKDF2-HMAC-SHA256 + salt (không lưu plaintext)</div>
              </div>
              <button type="button" class="btn btn-sm" id="adm-switch-acc">${window.icon('logOut', 'ico ico-sm')}<span>Đổi tài khoản</span></button>
            </div>

            <div class="table-wrap" style="margin-bottom:12px">
              <table class="data-table">
                <thead><tr><th>Vai trò</th><th>Quyền hạn hệ thống</th><th>Trạng thái</th></tr></thead>
                <tbody>
                  <tr>
                    <td><strong>Admin</strong></td>
                    <td>Toàn quyền: Drive API, Hành vi app, Đổi mật khẩu, Backup &amp; CV1–CV4</td>
                    <td>${state.role === 'Admin' ? badgeHtml('success', 'Đang dùng') : badgeHtml('muted', 'Sẵn sàng')}</td>
                  </tr>
                  <tr>
                    <td><strong>Operater</strong></td>
                    <td>Cấu hình &amp; vận hành đầy đủ CV1–CV4 (khóa mục quản trị hệ thống)</td>
                    <td>${state.role === 'Operater' ? badgeHtml('info', 'Đang dùng') : badgeHtml('muted', 'Sẵn sàng')}</td>
                  </tr>
                </tbody>
              </table>
            </div>

            <label class="checkbox-row" style="margin-bottom:14px">
              <input type="checkbox" id="adm-remember" ${appSet.remember_login ? 'checked' : ''} ${!admin ? 'disabled' : ''} />
              <span>Ghi nhớ phiên đăng nhập cho lần mở ứng dụng tiếp theo</span>
            </label>

            <div style="border-top:1px solid var(--color-border);padding-top:12px">
              <div style="font-weight:700;font-size:13px;margin-bottom:8px;display:flex;align-items:center;gap:6px">
                ${window.icon('lock', 'ico ico-sm')}<span>Đổi mật khẩu tài khoản (Chỉ Admin)</span>
              </div>
              <div class="form-grid">
                <div class="field">
                  <label>Tài khoản cần đổi</label>
                  <select id="pw-target" ${!admin ? 'disabled' : ''}>
                    <option value="Operater">Operater (Vận hành viên)</option>
                    <option value="Admin">Admin (Quản trị viên)</option>
                  </select>
                </div>
                <div class="field" id="pw-cur-wrap" style="display:none">
                  <label>Mật khẩu Admin hiện tại</label>
                  <input type="password" id="pw-current" placeholder="Bắt buộc khi đổi Admin" ${!admin ? 'disabled' : ''} />
                </div>
                <div class="field">
                  <label>Mật khẩu mới (tối thiểu 6 ký tự)</label>
                  <input type="password" id="pw-new" placeholder="Nhập mật khẩu mới..." ${!admin ? 'disabled' : ''} />
                </div>
                <div class="field">
                  <label>Xác nhận mật khẩu mới</label>
                  <input type="password" id="pw-confirm" placeholder="Nhập lại mật khẩu mới..." ${!admin ? 'disabled' : ''} />
                </div>
              </div>
              <button type="button" class="btn btn-primary btn-sm" id="btn-change-pw" style="margin-top:10px" ${!admin ? 'disabled' : ''}>
                ${window.icon('key', 'ico ico-sm')}<span>Cập nhật mật khẩu</span>
              </button>
            </div>
          </div>

          <!-- CARD 2: GOOGLE DRIVE API -->
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">${window.icon('key')}<span>Khóa Google Drive API Dùng Chung (credentials.json)</span></div>
                <div class="card-subtitle">Lưu an toàn trong thư mục dữ liệu ứng dụng (%LOCALAPPDATA%)</div>
              </div>
              ${cs.exists ? badgeHtml('success', 'Đã nạp khóa') : badgeHtml('warning', 'Chưa có khóa')}
            </div>
            <div class="form-grid">
              <div class="field full">
                <label>Đường dẫn file khóa hiện tại</label>
                <div class="input-row">
                  <input type="text" class="mono" value="${esc(cs.path || '')}" readonly />
                  <button type="button" class="btn btn-sm" id="adm-import-creds" ${!admin ? 'disabled' : ''}>${window.icon('folder', 'ico ico-sm')}<span>Chọn file...</span></button>
                  <button type="button" class="btn btn-sm" id="adm-paste-creds" ${!admin ? 'disabled' : ''}>Dán JSON</button>
                </div>
              </div>
              <div class="field full">
                <label>Email Service Account (Bot) — Chia sẻ quyền Viewer trên Google Drive</label>
                <div class="input-row">
                  <input type="text" class="mono" id="adm-bot-email" value="${esc(cs.email || '')}" readonly />
                  <button type="button" class="btn btn-sm" id="adm-copy-bot">${window.icon('copy', 'ico ico-sm')}<span>Copy</span></button>
                  <button type="button" class="btn btn-sm btn-info" id="adm-test-drive">Kiểm tra kết nối</button>
                </div>
              </div>
            </div>
          </div>
        </div>

        <div>
          <!-- CARD 3: HÀNH VI ỨNG DỤNG & DỮ LIỆU -->
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">${window.icon('sliders')}<span>Hành Vi Ứng Dụng &amp; Cảnh Báo</span></div>
                <div class="card-subtitle">Chạy nền trên khay hệ thống và cảnh báo nhấp nháy trước giờ gửi</div>
              </div>
            </div>

            <div class="behavior-row">
              <div>
                <div style="font-weight:600">Khởi động cùng Windows (Opt-in)</div>
                <div style="font-size:11.5px;color:var(--color-muted-foreground)">Chỉ ghi Registry HKCU Run khi Admin bật công tắc này (chống AV báo nhầm)</div>
              </div>
              <button type="button" class="switch ${state.autostartOs ? 'on' : ''}" data-beh="autostart_windows" ${!admin ? 'disabled' : ''}></button>
            </div>

            <div class="behavior-row">
              <div>
                <div style="font-weight:600">Thu nhỏ xuống khay hệ thống khi đóng</div>
                <div style="font-size:11.5px;color:var(--color-muted-foreground)">Giữ bộ lập lịch chạy nền kể cả khi đóng cửa sổ chính</div>
              </div>
              <button type="button" class="switch ${appSet.minimize_to_tray ? 'on' : ''}" data-beh="minimize_to_tray" ${!admin ? 'disabled' : ''}></button>
            </div>

            <div class="behavior-row">
              <div>
                <div style="font-weight:600">Thông báo khi chạy thành công</div>
                <div style="font-size:11.5px;color:var(--color-muted-foreground)">Hiện thông báo trên khay hệ thống Windows</div>
              </div>
              <button type="button" class="switch ${appSet.notify_on_success ? 'on' : ''}" data-beh="notify_on_success" ${!admin ? 'disabled' : ''}></button>
            </div>

            <div class="behavior-row">
              <div>
                <div style="font-weight:600">Thông báo khi xảy ra lỗi</div>
                <div style="font-size:11.5px;color:var(--color-muted-foreground)">Cảnh báo ngay để cán bộ vận hành xử lý kịp thời</div>
              </div>
              <button type="button" class="switch ${appSet.notify_on_error ? 'on' : ''}" data-beh="notify_on_error" ${!admin ? 'disabled' : ''}></button>
            </div>

            <div class="behavior-row">
              <div>
                <div style="font-weight:600">Cảnh báo nhấp nháy vàng trước giờ gửi</div>
                <div style="font-size:11.5px;color:var(--color-muted-foreground)">Nhắc kiểm tra số liệu trước mốc gửi tự động</div>
              </div>
              <div style="display:flex;align-items:center;gap:6px">
                <input type="number" id="adm-pre-min" class="mono" min="1" max="120" value="${esc(appSet.pre_alert_minutes || 5)}" style="width:56px;text-align:center;padding:4px" ${!admin ? 'disabled' : ''} />
                <span style="font-size:12px;color:var(--color-muted-foreground)">phút</span>
                <button type="button" class="btn btn-sm btn-warning" id="adm-test-alert">${window.icon('bell', 'ico ico-sm')}<span>Thử</span></button>
                <button type="button" class="switch ${appSet.pre_alert_enabled ? 'on' : ''}" data-beh="pre_alert_enabled" ${!admin ? 'disabled' : ''}></button>
              </div>
            </div>
          </div>

          <!-- CARD 4: CÔ LẬP DỮ LIỆU & SAO LƯU -->
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">${window.icon('folder')}<span>Lưu Trữ Dữ Liệu &amp; Sao Lưu Cấu Hình</span></div>
                <div class="card-subtitle">Cô lập dữ liệu khỏi thư mục cài đặt để đảm bảo an toàn khi nâng cấp</div>
              </div>
            </div>
            <div class="field" style="margin-bottom:10px">
              <label>Thư mục dữ liệu hiện tại (DATA_DIR)</label>
              <input type="text" class="mono" value="${esc(state.dataDir)}" readonly />
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
              <button type="button" class="btn btn-sm" id="adm-export-cfg" ${!admin ? 'disabled' : ''}>${window.icon('download', 'ico ico-sm')}<span>Xuất sao lưu config.json</span></button>
              <button type="button" class="btn btn-sm" id="adm-import-cfg" ${!admin ? 'disabled' : ''}>${window.icon('upload', 'ico ico-sm')}<span>Khôi phục từ bản sao lưu</span></button>
            </div>
          </div>

          <!-- CARD 5: TỰ ĐỘNG CẬP NHẬT TẠI CHỖ (GITHUB RELEASES — IN-PLACE AUTO-UPDATER) -->
          <div class="card" id="card-updater">
            <div class="card-header">
              <div>
                <div class="card-title">${window.icon('refresh')}<span>Cập Nhật Phiên Bản Tại Chỗ (GitHub Releases)</span></div>
                <div class="card-subtitle">Cập nhật trực tiếp không cần gỡ bản cũ, giữ nguyên 100% cấu hình &amp; khóa API</div>
              </div>
              <span class="badge badge-info mono">v${esc(state.buildInfo.version || state.version)} (${esc(state.buildInfo.build_id || 'dev')})</span>
            </div>

            <div class="form-grid" style="margin-bottom:10px">
              <div class="field full">
                <label>Nguồn cập nhật (GitHub Releases API hoặc đường dẫn thư mục mạng LAN)</label>
                <input type="text" class="mono" id="upd-source" value="${esc(appSet.update_source || 'https://api.github.com/repos/thanhbb86/Auto_Report_System/releases/latest')}" ${!admin ? 'disabled' : ''} />
              </div>
              <div class="field full">
                <label>GitHub Token (Chỉ cần điền nếu kho Private — quyền Contents: Read-only; để trống nếu Public)</label>
                <input type="password" id="upd-token" value="${esc(appSet.github_token || '')}" placeholder="github_pat_... (tùy chọn cho Repo Private)" ${!admin ? 'disabled' : ''} />
              </div>
            </div>

            <div id="upd-status-box" style="font-size:12.5px;margin-bottom:6px;color:${state.updateProgress.isError ? 'var(--color-destructive)' : 'var(--color-foreground)'}">
              ${esc(state.updateProgress.msg)}
            </div>

            <div class="progress-track ${state.updateProgress.active ? '' : 'hidden'}" id="upd-prog-wrap">
              <div class="progress-fill" id="upd-prog-bar" style="width:${state.updateProgress.pct}%"></div>
            </div>

            ${state.updateCheck && state.updateCheck.ok && state.updateCheck.has_update ? `
              <div class="preview-box" style="margin:8px 0">Phát hiện phiên bản mới: v${esc(state.updateCheck.remote_version)}\n${esc(state.updateCheck.notes || 'Bản cập nhật mới sẵn sàng cài đặt tại chỗ.')}</div>
            ` : ''}

            <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:8px">
              <button type="button" class="btn btn-sm btn-info" id="btn-upd-check">${window.icon('search', 'ico ico-sm')}<span>Kiểm tra bản mới</span></button>
              <button type="button" class="btn btn-sm btn-primary ${state.updateCheck && state.updateCheck.ok && state.updateCheck.has_update ? '' : 'hidden'}" id="btn-upd-apply" ${!admin ? 'disabled' : ''}>${window.icon('download', 'ico ico-sm')}<span>Cập nhật ngay &amp; Khởi động lại</span></button>
              <button type="button" class="btn btn-sm" id="btn-upd-zip" ${!admin ? 'disabled' : ''}>${window.icon('folder', 'ico ico-sm')}<span>Cập nhật từ file .ZIP</span></button>
              <button type="button" class="btn btn-sm" id="btn-upd-save" ${!admin ? 'disabled' : ''}>${window.icon('save', 'ico ico-sm')}<span>Lưu nguồn cập nhật</span></button>
            </div>
          </div>
        </div>
      </div>
    `;

    document.getElementById('adm-switch-acc').addEventListener('click', () => openLoginModal(true));

    const pwTarget = document.getElementById('pw-target');
    const pwCurWrap = document.getElementById('pw-cur-wrap');
    pwTarget.addEventListener('change', () => {
      pwCurWrap.style.display = pwTarget.value === 'Admin' ? 'flex' : 'none';
    });

    document.getElementById('btn-change-pw').addEventListener('click', async () => {
      const target = pwTarget.value;
      const curPw = document.getElementById('pw-current').value;
      const newPw = document.getElementById('pw-new').value;
      const cfmPw = document.getElementById('pw-confirm').value;
      if (newPw !== cfmPw) { toast('Xác nhận mật khẩu mới không khớp!', 'error'); return; }
      const r = await api().change_password(target, newPw, curPw);
      toast(r.message, r.ok ? 'success' : 'error');
      if (r.ok) {
        document.getElementById('pw-current').value = '';
        document.getElementById('pw-new').value = '';
        document.getElementById('pw-confirm').value = '';
      }
    });

    document.getElementById('adm-remember').addEventListener('change', async (e) => {
      const r = await api().set_behavior('remember_login', e.target.checked);
      if (r.ok) state.config.app_settings.remember_login = e.target.checked;
      toast(r.message, r.ok ? 'success' : 'error');
    });

    root.querySelectorAll('[data-beh]').forEach((sw) => {
      sw.addEventListener('click', async () => {
        const key = sw.getAttribute('data-beh');
        const nextVal = !sw.classList.contains('on');
        const r = await api().set_behavior(key, nextVal);
        if (r.ok) {
          sw.classList.toggle('on', nextVal);
          if (key === 'autostart_windows') state.autostartOs = r.autostart_os;
          state.config.app_settings[key] = nextVal;
          toast(r.message, 'success');
        } else toast(r.message, 'error');
      });
    });

    document.getElementById('adm-pre-min').addEventListener('change', async (e) => {
      const mins = parseInt(e.target.value, 10) || 5;
      const r = await api().set_behavior('pre_alert_minutes', mins);
      if (r.ok) state.config.app_settings.pre_alert_minutes = mins;
      toast(r.message, r.ok ? 'success' : 'error');
    });

    document.getElementById('adm-test-alert').addEventListener('click', async () => {
      const r = await api().test_pre_alert();
      if (r.ok && r.alert) showPreAlertModal(r.alert);
    });

    document.getElementById('adm-import-creds').addEventListener('click', async () => {
      const r = await api().import_credentials_file();
      if (r.ok) { state.credsStatus = r.creds_status; renderAdmin(root); toast(r.message, 'success'); }
      else if (r.message) toast(r.message, 'error');
    });

    document.getElementById('adm-paste-creds').addEventListener('click', () => {
      document.getElementById('paste-creds-textarea').value = '';
      document.getElementById('paste-creds-modal').classList.remove('hidden');
    });

    document.getElementById('adm-copy-bot').addEventListener('click', async () => {
      const txt = document.getElementById('adm-bot-email').value;
      await api().copy_to_clipboard(txt);
      toast('Đã sao chép địa chỉ Email Bot!', 'success');
    });

    document.getElementById('adm-test-drive').addEventListener('click', async () => {
      const r = await api().test_drive_connection();
      toast(r.message, r.ok ? 'info' : 'error');
    });

    document.getElementById('adm-export-cfg').addEventListener('click', async () => {
      const r = await api().export_config_backup();
      if (r.message) toast(r.message, r.ok ? 'success' : 'error');
    });

    document.getElementById('adm-import-cfg').addEventListener('click', async () => {
      const r = await api().import_config_backup();
      if (r.ok) {
        state.config = r.config;
        state.dashboard = r.dashboard;
        renderAdmin(root);
        toast(r.message, 'success');
      } else if (r.message) toast(r.message, 'error');
    });

    // Auto-Updater controls
    document.getElementById('btn-upd-save').addEventListener('click', async () => {
      const src = document.getElementById('upd-source').value.trim();
      const tok = document.getElementById('upd-token').value.trim();
      const r = await api().save_update_settings(src, tok);
      if (r.ok) {
        state.config.app_settings.update_source = src;
        state.config.app_settings.github_token = tok;
      }
      toast(r.message, r.ok ? 'success' : 'error');
    });

    document.getElementById('btn-upd-check').addEventListener('click', async () => {
      const src = document.getElementById('upd-source').value.trim();
      const tok = document.getElementById('upd-token').value.trim();
      state.updateProgress = { active: true, pct: 20, msg: 'Đang kết nối GitHub Releases để kiểm tra bản mới...', isError: false };
      renderAdmin(root);
      const r = await api().check_app_update(src, tok);
      if (!r.ok) toast(r.message, 'error');
    });

    document.getElementById('btn-upd-apply').addEventListener('click', async () => {
      const u = state.updateCheck;
      if (!u || !u.ok || !u.package_source) return;
      if (!window.confirm(`Cập nhật tại chỗ lên v${u.remote_version}?\nỨng dụng sẽ tải gói .zip, kiểm tra SHA-256, ghi đè bản mới (giữ nguyên 100% cấu hình) và tự khởi động lại.`)) return;
      state.updateProgress = { active: true, pct: 8, msg: 'Đang khởi chạy cập nhật tại chỗ...', isError: false };
      renderAdmin(root);
      const r = await api().apply_app_update(u.package_source, !!u.is_remote_url, u.sha256 || '', u.remote_version || '', !!u.use_octet_stream);
      if (!r.ok) toast(r.message, 'error');
    });

    document.getElementById('btn-upd-zip').addEventListener('click', async () => {
      const r = await api().apply_manual_zip_update();
      if (r.message) toast(r.message, r.ok ? 'info' : 'error');
    });
  }

  /* ==================== SAVE & POLLING ==================== */
  async function saveAllConfig(silent = false) {
    _clearCv4ManualSaveTimer();
    if (typeof window._collectCurrentPage === 'function') {
      try { window._collectCurrentPage(); } catch (_) {}
    }
    const res = await api().save_config(state.config);
    if (res.ok) {
      if (res.dashboard) state.dashboard = res.dashboard;
      if (!silent) toast(res.message || 'Đã lưu toàn bộ cấu hình!', 'success');
    } else {
      toast(res.message || 'Không thể lưu cấu hình!', 'error');
    }
  }

  async function refreshDashboard(forceRender = false) {
    if (!api()) return;
    const res = await api().get_dashboard_state();
    if (!res) return;
    const nextSig = JSON.stringify(res.dashboard || {});
    const changed = nextSig !== state.dashSignature;
    state.dashSignature = nextSig;
    state.dashboard = res.dashboard;
    const schedTxt = document.getElementById('sched-status-text');
    if (schedTxt) schedTxt.textContent = `Lập lịch nền (${res.total_scheduled_jobs || 0} mốc giờ)`;
    if (res.pending_alerts && res.pending_alerts.length > 0 && !state.activeAlert) {
      showPreAlertModal(res.pending_alerts[0]);
    }
    if (state.page === 'dashboard' && (changed || forceRender)) {
      renderDashboard(document.getElementById('workspace-root'));
    }
  }

  async function pollLogs() {
    if (!api()) return;
    const res = await api().get_logs(state.logIndex);
    if (!res || !res.lines || !res.lines.length) return;
    state.logIndex = res.next_index;
    const body = document.getElementById('log-body');
    const frag = document.createDocumentFragment();
    res.lines.forEach((line) => {
      state.logs.push(line);
      const div = document.createElement('div');
      if (line.includes('[✓]') || line.includes('[OK]')) div.className = 'log-line-ok';
      else if (line.includes('[X]') || line.includes('LỖI')) div.className = 'log-line-err';
      else if (line.includes('[!]') || line.includes('[⚠️]')) div.className = 'log-line-warn';
      else if (line.includes('[*]') || line.includes('[+]')) div.className = 'log-line-info';
      div.textContent = line;
      frag.appendChild(div);
    });
    body.appendChild(frag);
    body.scrollTop = body.scrollHeight;
    document.getElementById('log-count-badge').textContent = `${state.logs.length} dòng`;
  }

  /* ==================== MODALS ==================== */
  function openLoginModal(isSwitch = false) {
    state.loginModeSwitch = isSwitch;
    state.loginSelectedRole = state.role === 'Operater' ? 'Operater' : 'Admin';
    const modal = document.getElementById('login-modal');
    const pw = document.getElementById('login-password');
    const err = document.getElementById('login-error');
    const rem = document.getElementById('login-remember');
    const cancelBtn = document.getElementById('btn-login-cancel');
    pw.value = '';
    err.classList.add('hidden');
    rem.checked = !!(state.config && state.config.app_settings && state.config.app_settings.remember_login);
    cancelBtn.textContent = isSwitch ? 'Hủy bỏ' : 'Thoát ứng dụng';
    updateLoginRoleSelection();
    modal.classList.remove('hidden');
    setTimeout(() => pw.focus(), 80);
  }

  function updateLoginRoleSelection() {
    document.querySelectorAll('#login-role-grid .role-choice').forEach((el) => {
      el.classList.toggle('selected', el.getAttribute('data-role') === state.loginSelectedRole);
    });
    document.getElementById('login-role-label').textContent = state.loginSelectedRole;
  }

  function showPreAlertModal(alertObj) {
    state.activeAlert = alertObj;
    document.getElementById('pre-alert-title').textContent = `CẢNH BÁO: SẮP ĐẾN GIỜ BÁO CÁO (Còn ~${alertObj.remaining_mins} phút)`;
    document.getElementById('pre-alert-msg').textContent = `Sắp đến giờ chạy: ${alertObj.task_name}. Vui lòng kiểm tra lại số liệu trước khi gửi!`;
    document.getElementById('pre-alert-time').textContent = `Giờ gửi tự động: ${alertObj.schedule_time}`;
    document.getElementById('pre-alert-modal').classList.remove('hidden');
  }

  window.showCloseConfirmModal = function () {
    document.getElementById('close-modal').classList.remove('hidden');
  };

  /* ==================== BOOTSTRAP ==================== */
  function bindGlobalEvents() {
    document.querySelectorAll('#sidebar-nav .nav-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (_cv4FlushPending) _cv4FlushPending();
        if (typeof window._collectCurrentPage === 'function') {
          try { window._collectCurrentPage(); } catch (_) {}
        }
        setPage(btn.getAttribute('data-page'));
      });
    });

    document.getElementById('btn-theme-toggle').addEventListener('click', async () => {
      const next = state.theme === 'dark' ? 'light' : 'dark';
      applyTheme(next);
      if (api()) await api().set_theme(next);
    });

    document.getElementById('btn-save-all').addEventListener('click', () => saveAllConfig(false));
    document.getElementById('btn-switch-account').addEventListener('click', () => openLoginModal(true));
    document.getElementById('btn-quit-app').addEventListener('click', () => {
      document.getElementById('close-modal').classList.remove('hidden');
    });

    // Log controls
    document.getElementById('btn-clear-logs').addEventListener('click', async () => {
      await api().clear_logs();
      state.logs = [];
      state.logIndex = 0;
      document.getElementById('log-body').innerHTML = '';
      document.getElementById('log-count-badge').textContent = '0 dòng';
    });
    document.getElementById('btn-toggle-logs').addEventListener('click', () => {
      state.logCollapsed = !state.logCollapsed;
      document.getElementById('log-drawer').classList.toggle('collapsed', state.logCollapsed);
      document.getElementById('btn-toggle-logs').textContent = state.logCollapsed ? 'Mở rộng' : 'Thu gọn';
    });

    // Login modal events
    document.querySelectorAll('#login-role-grid .role-choice').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.loginSelectedRole = btn.getAttribute('data-role');
        updateLoginRoleSelection();
        document.getElementById('login-password').focus();
      });
    });
    let pwVisible = false;
    const eyeBtn = document.getElementById('btn-toggle-login-pw');
    eyeBtn.innerHTML = window.icon('eye');
    eyeBtn.addEventListener('click', () => {
      pwVisible = !pwVisible;
      document.getElementById('login-password').type = pwVisible ? 'text' : 'password';
      eyeBtn.innerHTML = window.icon(pwVisible ? 'eyeOff' : 'eye');
    });

    const submitLogin = async () => {
      const pw = document.getElementById('login-password').value;
      const rem = document.getElementById('login-remember').checked;
      const errEl = document.getElementById('login-error');
      const res = await api().login(state.loginSelectedRole, pw, rem);
      if (res.ok) {
        state.authenticated = true;
        state.role = res.role;
        state.roleMeta = res.role_meta;
        if (state.config && state.config.app_settings) state.config.app_settings.remember_login = rem;
        updateSidebarRoleUI();
        document.getElementById('login-modal').classList.add('hidden');
        renderCurrentPage();
        toast(res.message, 'success');
      } else {
        errEl.textContent = res.message;
        errEl.classList.remove('hidden');
        document.getElementById('login-password').select();
      }
    };
    document.getElementById('btn-login-submit').addEventListener('click', submitLogin);
    document.getElementById('login-password').addEventListener('keydown', (e) => { if (e.key === 'Enter') submitLogin(); });
    document.getElementById('btn-login-cancel').addEventListener('click', () => {
      if (state.loginModeSwitch) document.getElementById('login-modal').classList.add('hidden');
      else api().quit_app();
    });

    // Password visibility toggle for CV1–CV3 (delegated, zero listener leak)
    document.addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-toggle-pw]');
      if (!btn) return;
      const input = document.getElementById(btn.getAttribute('data-toggle-pw'));
      if (!input) return;
      const show = input.type === 'password';
      input.type = show ? 'text' : 'password';
      btn.innerHTML = window.icon(show ? 'eyeOff' : 'eye');
      btn.title = show ? 'Ẩn mật khẩu' : 'Hiện mật khẩu';
      btn.setAttribute('aria-pressed', String(show));
    });

    // Paste creds modal
    document.getElementById('btn-paste-cancel').addEventListener('click', () => {
      document.getElementById('paste-creds-modal').classList.add('hidden');
    });
    document.getElementById('btn-paste-save').addEventListener('click', async () => {
      const txt = document.getElementById('paste-creds-textarea').value.trim();
      const r = await api().save_pasted_credentials(txt);
      if (r.ok) {
        state.credsStatus = r.creds_status;
        document.getElementById('paste-creds-modal').classList.add('hidden');
        if (state.page === 'admin') renderAdmin(document.getElementById('workspace-root'));
        toast(r.message, 'success');
      } else toast(r.message, 'error');
    });

    // Pre-alert modal
    document.getElementById('btn-alert-dismiss').addEventListener('click', () => {
      document.getElementById('pre-alert-modal').classList.add('hidden');
      state.activeAlert = null;
    });
    document.getElementById('btn-alert-goto').addEventListener('click', () => {
      const a = state.activeAlert;
      document.getElementById('pre-alert-modal').classList.add('hidden');
      state.activeAlert = null;
      if (a) setPage(a.group_key, a.sub_key);
    });

    // Close modal
    document.getElementById('btn-close-cancel').addEventListener('click', () => {
      document.getElementById('close-modal').classList.add('hidden');
    });
    document.getElementById('btn-close-tray').addEventListener('click', async () => {
      document.getElementById('close-modal').classList.add('hidden');
      await api().hide_to_tray();
    });
    document.getElementById('btn-close-quit').addEventListener('click', async () => {
      document.getElementById('close-modal').classList.add('hidden');
      await api().quit_app();
    });
  }

  window.AppEvents = {
    onZaloPreview(subKey, preview) {
      if (!subKey) return;
      state.zaloPreviews[subKey] = preview || '';
      if (state.page === 'cv4' && state.subtabs.cv4 === subKey) {
        renderCV4(document.getElementById('workspace-root'));
      }
    },
    onUpdateCheckResult(res) {
      state.updateCheck = res;
      if (res && res.ok) {
        if (res.has_update) {
          state.updateProgress = {
            active: false,
            pct: 0,
            msg: `Đã có phiên bản mới v${res.remote_version} (hiện tại v${res.current_version}). Sẵn sàng cập nhật tại chỗ!`,
            isError: false,
          };
          toast(`Có bản cập nhật mới v${res.remote_version}!`, 'success');
        } else {
          state.updateProgress = {
            active: false,
            pct: 0,
            msg: `Bạn đang sử dụng phiên bản mới nhất (v${res.current_version}).`,
            isError: false,
          };
          toast(`Đã là phiên bản mới nhất (v${res.current_version}).`, 'info');
        }
      } else {
        const err = (res && res.error) || 'Không thể kiểm tra cập nhật.';
        state.updateProgress = { active: false, pct: 0, msg: err, isError: true };
        toast(err, 'error');
      }
      if (state.page === 'admin') renderAdmin(document.getElementById('workspace-root'));
    },
    onUpdateProgress(pct, msg, done, isErr) {
      state.updateProgress = { active: !done, pct: pct || 0, msg: msg || '', isError: !!isErr };
      if (isErr) toast(msg, 'error');
      if (state.page === 'admin') {
        const box = document.getElementById('upd-status-box');
        const wrap = document.getElementById('upd-prog-wrap');
        const bar = document.getElementById('upd-prog-bar');
        if (box) {
          box.textContent = msg || '';
          box.style.color = isErr ? 'var(--color-destructive)' : 'var(--color-foreground)';
        }
        if (wrap) wrap.classList.toggle('hidden', !!done);
        if (bar) bar.style.width = `${pct || 0}%`;
      }
    },
  };

  async function initApp() {
    hydrateStaticIcons();
    bindGlobalEvents();
    const st = await api().get_initial_state();
    state.version = st.version || '2.0.0';
    state.buildInfo = st.build_info || { version: state.version, build_id: 'dev' };
    state.isFrozen = !!st.is_frozen;
    state.dataDir = st.data_dir || '';
    state.authenticated = !!st.authenticated;
    state.role = st.role || 'Admin';
    state.roleMeta = st.role_meta;
    state.config = st.config;
    state.dashboard = st.dashboard;
    state.credsStatus = st.creds_status;
    state.autostartOs = !!st.autostart_os;

    const verLabel = document.getElementById('app-version-label');
    if (verLabel) verLabel.textContent = `VNPD Ops Console v${state.version}`;
    applyTheme(st.theme || 'dark');
    updateSidebarRoleUI();
    renderCurrentPage();

    if (!state.authenticated) openLoginModal(false);

    // Non-overlapping polling loops (không chồng chéo IPC nếu cầu nối đang bận)
    const runLogPollLoop = async () => {
      try { await pollLogs(); } catch (_) {}
      setTimeout(runLogPollLoop, 1200);
    };
    const runDashPollLoop = async () => {
      try { await refreshDashboard(false); } catch (_) {}
      setTimeout(runDashPollLoop, 5000);
    };
    runLogPollLoop();
    setTimeout(runDashPollLoop, 5000);
  }

  window.addEventListener('pywebviewready', initApp);
})();
