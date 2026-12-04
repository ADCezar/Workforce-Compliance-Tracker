(function () {
    const $ = id => document.getElementById(id);
    const I18N = window.WctI18n;
    const DEMO = window.WctDemoEngine;

    const app = {
        backendOnline: false,
        smtp: { configured: false, host: '', from_email: 'compliance@example.com' },
        lang: localStorage.getItem('wct_lang') === 'ro' ? 'ro' : 'en',
        theme: localStorage.getItem('wct_theme') === 'dark' ? 'dark' : 'light',
        railCollapsed: localStorage.getItem('wct_rail_collapsed') === '1',
        activeTab: 'overview',
        dashboard: null,
        employees: [],
        activeCampaignId: null,
        activeCampaign: null,
        presets: [],
        importPayload: null,
        importPreview: null,
        empFilters: { search: '', department: '', service_unit: '', track: '', state: '', duration: '', contract_status: '' },
        showFullCnp: false,
        campNameManual: false,
        empContractManual: false,
        emailTemplateFocusId: 'globalEmailBody',
        emailTemplatesMeta: null,
        lastFocusedEl: null,
        empLoadSeq: 0
    };

    const SUB_MAP = {
        overview: 'subOverview',
        employees: 'subEmployees',
        campaigns: 'subCampaigns',
        import: 'subImport',
        dispatch: 'subDispatch',
        tracks: 'subTracks'
    };
    const TITLE_MAP = {
        overview: 'navOverview',
        employees: 'navEmployees',
        campaigns: 'navCampaigns',
        import: 'navImport',
        dispatch: 'navDispatch',
        tracks: 'navTracks'
    };

    const FA_KEYS = ['pending', 'to_notify', 'to_send', 'email_sent', 'in_progress', 'role_change', 'reschedule', 'fa_ok'];

    function t(key) { return I18N.t(app.lang, key); }
    function faLabel(st) { return I18N.dict[app.lang].faLabels[st] || st; }
    function stateLabel(st) { return I18N.dict[app.lang].stateLabels[st] || st; }
    function contractLabel(st) { return I18N.dict[app.lang].contractLabels[st] || st; }
    function trackName(tr) { return app.lang === 'ro' ? (tr.label_ro || tr.label_en) : (tr.label_en || tr.slug); }

    function formatSuspensionInfo(raw, lang) {
        const s = String(raw || '').trim();
        if (!s) return '';
        const ro = lang === 'ro';
        const colonIdx = s.indexOf(':');
        const head = colonIdx >= 0 ? s.slice(0, colonIdx).trim() : s;
        const tail = colonIdx >= 0 ? s.slice(colonIdx + 1).trim() : '';
        const suffix = tail ? `: ${tail}` : '';
        const hl = head.toLowerCase();
        if (hl.includes('ccc')) return `${ro ? 'Concediu creștere copil (CCC)' : 'Parental Leave (CCC)'}${suffix}`;
        if (hl === 'cm' || hl.includes('medical')) return `${ro ? 'Concediu medical (CM)' : 'Medical Leave (CM)'}${suffix}`;
        if (hl.includes('cfp')) return `${ro ? 'Concediu fără plată (CFP)' : 'Unpaid Leave (CFP)'}${suffix}`;
        if (hl.includes('decedat')) return `${ro ? 'Decedat' : 'Deceased'}${suffix}`;
        if (hl.includes('demisie')) return `${ro ? 'Demisie' : 'Resigned'}${suffix}`;
        if (hl.includes('pensionar')) return `${ro ? 'Pensionare' : 'Retired'}${suffix}`;
        if (hl.includes('acord')) return `${ro ? 'Acordul părților' : 'Mutual Agreement'}${suffix}`;
        if (hl.includes('concedier')) return `${ro ? 'Concediere' : 'Dismissal'}${suffix}`;
        if (hl.includes('expirare')) return `${ro ? 'Expirare CIM' : 'Contract Expired'}${suffix}`;
        if (hl.includes('inapt')) return `${ro ? 'Inapt temporar' : 'Temporarily Unfit'}${suffix}`;
        if (hl.includes('revenit')) return `${ro ? 'Revenit în activitate' : 'Resumed Active'}${suffix}`;
        if (hl.includes('detaș') || hl.includes('detas')) return `${ro ? 'Detașat' : 'Seconded'}${suffix}`;
        if (hl.includes('încetare') || hl.includes('incetare')) return `${ro ? 'Încetare CIM' : 'Contract Ended'}${suffix}`;
        if (hl.includes('suspend')) return `${ro ? 'Suspendare CIM' : 'Suspended'}${suffix}`;
        return s;
    }

    function esc(s) {
        return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }

    function safeHexColor(raw, fallback = '#2563eb') {
        const s = String(raw ?? '').trim();
        return /^#[0-9a-fA-F]{6}$/.test(s) ? s : fallback;
    }

    function safeCsvCell(v) {
        const s = String(v ?? '');
        const neutralized = /^[=+\-@]/.test(s) ? `'${s}` : s;
        return `"${neutralized.replace(/"/g, '""')}"`;
    }

    let toastTimer = null;
    function showToast(msg, kind = 'ok') {
        const el = $('toastBanner');
        el.textContent = msg;
        el.className = `toast ${kind}`;
        clearTimeout(toastTimer);
        toastTimer = setTimeout(() => el.classList.add('hidden'), 4200);
    }

    async function runSafe(fn) {
        try {
            return await fn();
        } catch (err) {
            showToast(err?.message || String(err), 'err');
            return undefined;
        }
    }

    async function apiJson(url, opts = {}) {
        const resp = await fetch(url, {
            headers: { 'Content-Type': 'application/json', ...(opts.headers || {}) },
            ...opts
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
        return data;
    }

    function downloadBlob(bytesOrBlob, filename, mime) {
        const blob = bytesOrBlob instanceof Blob ? bytesOrBlob : new Blob([bytesOrBlob], { type: mime || 'application/octet-stream' });
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    }

    function applyTheme(theme) {
        app.theme = theme === 'dark' ? 'dark' : 'light';
        document.documentElement.setAttribute('data-theme', app.theme);
        localStorage.setItem('wct_theme', app.theme);
        $('themeIconMoon').classList.toggle('hidden', app.theme === 'dark');
        $('themeIconSun').classList.toggle('hidden', app.theme === 'light');
        $('themeToggleLabel').textContent = app.theme === 'dark'
            ? (app.lang === 'ro' ? 'Luminos' : 'Light')
            : (app.lang === 'ro' ? 'Întunecat' : 'Dark');
    }

    function applyRailCollapsed(collapsed) {
        app.railCollapsed = Boolean(collapsed);
        localStorage.setItem('wct_rail_collapsed', app.railCollapsed ? '1' : '0');
        const rail = $('leftRail');
        const btn = $('railCollapseBtn');
        if (rail) rail.classList.toggle('collapsed', app.railCollapsed);
        if (btn) {
            btn.setAttribute('aria-expanded', app.railCollapsed ? 'false' : 'true');
            const chev = btn.querySelector('.collapse-chevron');
            if (chev) chev.textContent = app.railCollapsed ? '›' : '‹';
            const labelTxt = app.railCollapsed
                ? (app.lang === 'ro' ? 'Extinde meniul' : 'Expand sidebar')
                : (app.lang === 'ro' ? 'Restrânge meniul' : 'Collapse sidebar');
            if (app.railCollapsed) btn.setAttribute('aria-label', labelTxt);
            else btn.removeAttribute('aria-label');
            btn.title = labelTxt;
        }
    }

    function applyLanguage(lang) {
        app.lang = lang === 'ro' ? 'ro' : 'en';
        localStorage.setItem('wct_lang', app.lang);
        $('langSwitch').querySelectorAll('.seg-btn').forEach(b => {
            const active = b.dataset.lang === app.lang;
            b.classList.toggle('active', active);
            b.setAttribute('aria-pressed', active ? 'true' : 'false');
        });
        I18N.applyDom(app.lang);
        $('viewTitle').textContent = t(TITLE_MAP[app.activeTab] || 'navOverview');
        $('viewSubtitle').textContent = t(SUB_MAP[app.activeTab] || 'subOverview');
        applyTheme(app.theme);
        applyRailCollapsed(app.railCollapsed);
        if (app.dashboard) renderAll();
    }

    function switchTab(tabId) {
        app.activeTab = tabId;
        document.querySelectorAll('#mainNav .nav-item').forEach(b => {
            const active = b.dataset.tab === tabId;
            b.classList.toggle('active', active);
            if (active) b.setAttribute('aria-current', 'page');
            else b.removeAttribute('aria-current');
        });
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('active', p.id === `tab-${tabId}`));
        $('viewTitle').textContent = t(TITLE_MAP[tabId] || 'navOverview');
        $('viewSubtitle').textContent = t(SUB_MAP[tabId] || 'subOverview');
        $('leftRail').classList.remove('open');
        $('navBackdrop').classList.add('hidden');
        if (tabId === 'employees') runSafe(() => loadEmployees());
        if (tabId === 'campaigns' || tabId === 'dispatch') runSafe(() => loadCampaignDetails());
    }

    async function refreshWorkspace() {
        if (app.backendOnline) {
            const [dash, presetsRes] = await Promise.all([apiJson('/api/dashboard'), apiJson('/api/presets')]);
            app.dashboard = dash;
            app.presets = presetsRes.presets || [];
        } else {
            app.dashboard = DEMO.getDashboard();
            app.presets = [];
        }
        const camps = app.dashboard.campaigns || [];
        if (!camps.some(c => c.id === app.activeCampaignId)) {
            app.activeCampaignId = camps[0]?.id || null;
        }
        renderAll();
        await Promise.all([loadEmployees(), loadCampaignDetails()]);
    }

    function renderAll() {
        const d = app.dashboard;
        if (!d) return;
        const s = d.summary;

        // Nav counters
        $('navEmpCount').textContent = s.total_employees;
        const urgentCnt = s.overdue_checks + s.due_30_checks;
        $('navUrgentBadge').textContent = urgentCnt;
        $('navUrgentBadge').classList.toggle('hidden', urgentCnt === 0);
        if ($('railAlertText')) $('railAlertText').textContent = `${s.overdue_checks} / ${s.due_30_checks}`;
        if ($('railOverdueCount')) $('railOverdueCount').textContent = s.overdue_checks;
        if ($('railDue30Count')) $('railDue30Count').textContent = s.due_30_checks;

        // Section context headers
        const ro = app.lang === 'ro';
        const dateStr = new Date().toLocaleDateString(ro ? 'ro-RO' : 'en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
        if ($('overviewDateMeta')) {
            $('overviewDateMeta').textContent = ro
                ? `La data de ${dateStr} · Doar contracte active`
                : `As of ${dateStr} · Active contracts only`;
        }
        if ($('overviewActivePill')) {
            $('overviewActivePill').textContent = ro
                ? `${s.active_employees} salariați activi`
                : `${s.active_employees} active employees`;
        }
        if ($('empDirectorySummary')) {
            $('empDirectorySummary').textContent = ro
                ? `${s.total_employees} salariați · ${s.active_employees} activi · ${s.suspended_employees} suspendați · ${s.ended_employees} încheiați`
                : `${s.total_employees} employees · ${s.active_employees} active · ${s.suspended_employees} suspended · ${s.ended_employees} ended`;
        }

        // KPI strip
        $('kpiActive').textContent = s.active_employees;
        $('kpiInactiveMeta').textContent = app.lang === 'ro'
            ? `${s.suspended_employees} suspendați · ${s.ended_employees} încheiați`
            : `${s.suspended_employees} suspended · ${s.ended_employees} ended`;
        $('kpiOverdue').textContent = s.overdue_checks;
        $('kpiDue30').textContent = s.due_30_checks;
        $('kpiDue60Meta').innerHTML = app.lang === 'ro'
            ? `<strong style="color:var(--info-ink)">+${s.due_60_checks}</strong> expiră în 31–60 zile`
            : `<strong style="color:var(--info-ink)">+${s.due_60_checks}</strong> due in 31–60 days`;
        $('kpiValid').textContent = s.valid_checks;
        $('kpiCampaignsMeta').textContent = app.lang === 'ro'
            ? `${s.active_campaigns} cicluri active`
            : `${s.active_campaigns} active cycle(s)`;

        renderTrackHealth(d.tracks);
        renderUrgentPreview(d.urgent_items);
        renderHeatmap(d.service_heatmap);
        populateFilterDropdowns();
        renderCampaignSelector();
        renderContacts(d.contacts);
        renderTracksManage(d.tracks);
        renderAuditLog(d.audit_recent);
        if (app.activeTab === 'employees') renderEmployeesTable();
        if (app.activeTab === 'dispatch') renderDispatchPreviews();
    }

    function renderTrackHealth(tracks) {
        const host = $('trackHealthList');
        host.innerHTML = '';
        const ro = app.lang === 'ro';
        tracks.forEach(tr => {
            const c = tr.counts || {};
            const total = Math.max(1, (c.valid || 0) + (c.due_60 || 0) + (c.due_30 || 0) + (c.overdue || 0));
            const altLabel = ro ? (tr.label_en || '') : (tr.label_ro || '');
            const card = document.createElement('div');
            card.className = 'track-bar-card';
            card.innerHTML = `
                <div class="track-bar-top">
                    <span><span class="status-dot" style="background:${safeHexColor(tr.color)};margin-right:7px;"></span>${esc(trackName(tr))}</span>
                </div>
                <div class="track-bar-sub">${esc(altLabel)}${altLabel ? ' · ' : ''}${c.enrolled || 0} ${ro ? 'înrolați' : 'enrolled'}${c.conditional ? ` · ${c.conditional} ${ro ? 'condiționat' : 'conditional'}` : ''}</div>
                <div class="stacked-bar">
                    <span class="seg-valid" style="width:${((c.valid || 0) / total) * 100}%"></span>
                    <span class="seg-due60" style="width:${((c.due_60 || 0) / total) * 100}%"></span>
                    <span class="seg-due30" style="width:${((c.due_30 || 0) / total) * 100}%"></span>
                    <span class="seg-overdue" style="width:${((c.overdue || 0) / total) * 100}%"></span>
                </div>
                <div class="track-legend-grid">
                    <div>
                        <span class="track-legend-num" style="color:var(--success-ink)">${c.valid || 0}</span>
                        <span class="track-legend-lbl">${stateLabel('valid')}</span>
                    </div>
                    <div>
                        <span class="track-legend-num" style="color:var(--info-ink)">${c.due_60 || 0}</span>
                        <span class="track-legend-lbl">${stateLabel('due_60')}</span>
                    </div>
                    <div>
                        <span class="track-legend-num" style="color:var(--warn-ink)">${c.due_30 || 0}</span>
                        <span class="track-legend-lbl">${stateLabel('due_30')}</span>
                    </div>
                    <div>
                        <span class="track-legend-num" style="color:var(--danger-ink)">${c.overdue || 0}</span>
                        <span class="track-legend-lbl">${stateLabel('overdue')}</span>
                    </div>
                </div>`;
            host.appendChild(card);
        });
    }

    async function openEmployeeById(empId, fallbackName = '') {
        let found = app.employees.find(e => e.id === Number(empId));
        if (!found) {
            if (app.backendOnline) {
                const res = await apiJson(`/api/employees?search=${encodeURIComponent(fallbackName)}`);
                found = (res.employees || []).find(e => e.id === Number(empId));
            } else {
                found = DEMO.listEmployees({}).find(e => e.id === Number(empId));
            }
        }
        if (found) openEmpDrawer(found);
    }

    function renderUrgentPreview(items) {
        const host = $('urgentPreviewList');
        host.innerHTML = '';
        if (!items || !items.length) {
            host.innerHTML = `<p class="muted small">${app.lang === 'ro' ? 'Toate fișele sunt la zi!' : 'All active checks are currently compliant.'}</p>`;
            return;
        }
        items.slice(0, 6).forEach(it => {
            const row = document.createElement('div');
            row.className = 'urgent-row clickable-row';
            row.setAttribute('role', 'button');
            row.setAttribute('tabindex', '0');
            const lbl = app.lang === 'ro' ? it.track_label_ro : it.track_label_en;
            const daysTxt = it.days_left < 0
                ? `${Math.abs(it.days_left)}d ${app.lang === 'ro' ? 'depășit' : 'overdue'}`
                : `${it.days_left}d`;
            row.innerHTML = `
                <div>
                    <div class="strong">${esc(it.full_name)} <span class="muted small">· ${esc(it.service_unit)}</span></div>
                    <div class="small muted">${esc(lbl)} · ${it.duration_months || 12}m · ${app.lang === 'ro' ? 'Valid' : 'Valid'}: ${esc(it.valid_until || '-')}${it.conditional ? ' · <strong>Cond.</strong>' : ''}</div>
                </div>
                <span class="badge badge-${esc(it.state)}">${esc(daysTxt)}</span>`;
            const activate = () => runSafe(() => openEmployeeById(it.employee_id, it.full_name));
            row.addEventListener('click', activate);
            row.addEventListener('keydown', ev => {
                if (ev.key === 'Enter' || ev.key === ' ') {
                    ev.preventDefault();
                    activate();
                }
            });
            host.appendChild(row);
        });
    }

    function renderHeatmap(rows) {
        const tbody = $('heatmapTableBody');
        tbody.innerHTML = '';
        const ro = app.lang === 'ro';
        (rows || []).forEach(r => {
            const tr = document.createElement('tr');
            tr.className = 'clickable-row';
            tr.tabIndex = 0;
            tr.setAttribute('aria-label', `${ro ? 'Filtrează salariații pentru' : 'Filter employees by'} ${r.service_unit}`);
            tr.innerHTML = `
                <td class="strong">${esc(r.service_unit)}</td>
                <td class="muted">${esc(r.department || '—')}</td>
                <td>${r.headcount}</td>
                <td><span class="badge ${r.overdue ? 'badge-overdue' : 'badge-pending'}">${r.overdue}</span></td>
                <td><span class="badge ${r.due_30 ? 'badge-due_30' : 'badge-pending'}">${r.due_30}</span></td>
                <td><span class="badge ${r.due_60 ? 'badge-due_60' : 'badge-pending'}">${r.due_60}</span></td>
                <td>${r.short_cycle}</td>
                <td><span class="badge badge-valid">${r.valid}</span></td>`;
            const activate = () => {
                app.empFilters.service_unit = r.service_unit;
                $('empUnitFilter').value = r.service_unit;
                switchTab('employees');
            };
            tr.addEventListener('click', activate);
            tr.addEventListener('keydown', ev => {
                if (ev.key === 'Enter' || ev.key === ' ') {
                    ev.preventDefault();
                    activate();
                }
            });
            tbody.appendChild(tr);
        });
    }

    function populateFilterDropdowns() {
        const d = app.dashboard;
        const fill = (el, firstLabel, items, curVal) => {
            el.innerHTML = `<option value="">${esc(firstLabel)}</option>` + items.map(x => {
                const val = typeof x === 'string' ? x : x.val;
                const lbl = typeof x === 'string' ? x : x.lbl;
                return `<option value="${esc(val)}">${esc(lbl)}</option>`;
            }).join('');
            el.value = curVal || '';
        };
        const ro = app.lang === 'ro';
        fill($('empDeptFilter'), ro ? 'Toate Direcțiile' : 'All Divisions', d.filters.departments, app.empFilters.department);
        fill($('empUnitFilter'), ro ? 'Toate Compartimentele' : 'All Service Units', d.filters.service_units, app.empFilters.service_unit);
        fill($('empTrackFilter'), ro ? 'Toate Categoriile' : 'All Tracks', d.tracks.map(t => ({ val: t.slug, lbl: trackName(t) })), app.empFilters.track);
        fill($('empStateFilter'), ro ? 'Toate Statusurile' : 'All Statuses', [
            { val: 'overdue', lbl: stateLabel('overdue') },
            { val: 'due_30', lbl: stateLabel('due_30') },
            { val: 'due_60', lbl: stateLabel('due_60') },
            { val: 'valid', lbl: stateLabel('valid') },
            { val: 'missing', lbl: stateLabel('missing') }
        ], app.empFilters.state);
        fill($('empDurationFilter'), ro ? 'Toate Duratele' : 'All Durations', [
            { val: '3', lbl: ro ? '3 luni' : '3 months' },
            { val: '6', lbl: ro ? '6 luni' : '6 months' },
            { val: '12', lbl: ro ? '12 luni' : '12 months' }
        ], app.empFilters.duration);
        fill($('empContractFilter'), ro ? 'Contract: Toate' : 'Contract: All', [
            { val: 'active', lbl: contractLabel('active') },
            { val: 'suspended', lbl: contractLabel('suspended') },
            { val: 'ended', lbl: contractLabel('ended') }
        ], app.empFilters.contract_status);
        if ($('clearEmpFiltersBtn')) {
            $('clearEmpFiltersBtn').disabled = !Object.values(app.empFilters).some(Boolean);
        }

        // Bulk service filter + campaign track select
        fill($('campBulkUnit'), ro ? 'Toate Compartimentele' : 'All Service Units', d.filters.service_units, '');
        $('campBulkFa').innerHTML = `<option value="">${ro ? 'Păstrează Status FA' : 'Keep FA Status'}</option>` + FA_KEYS.map(k => `<option value="${k}">${esc(faLabel(k))}</option>`).join('');
        $('campTrackSelect').innerHTML = d.tracks.map(t => `<option value="${esc(t.slug)}">${esc(trackName(t))}</option>`).join('');

        // Drawer datalists & localized contract select
        const fillDatalist = (id, vals) => {
            const dl = $(id);
            if (dl) dl.innerHTML = (vals || []).map(v => `<option value="${esc(v)}">`).join('');
        };
        fillDatalist('datalistServiceUnits', d.filters.service_units);
        fillDatalist('datalistDepartments', d.filters.departments);
        fillDatalist('datalistJobTitles', d.filters.job_titles || []);
        fillDatalist('datalistSuspReasons', ro
            ? ['CCC', 'CM', 'CFP', 'Inapt temporar', 'Suspendare CIM']
            : ['CCC (Parental Leave)', 'CM (Medical Leave)', 'CFP (Unpaid Leave)', 'Temporarily Unfit', 'Suspended']);
        fillDatalist('datalistEndedReasons', ro
            ? ['Încetare CIM', 'Demisie', 'Acordul părților', 'Expirare CIM', 'Concediere', 'Pensionare', 'Decedat']
            : ['Contract Ended', 'Resigned', 'Mutual Agreement', 'Contract Expired', 'Dismissal', 'Retired', 'Deceased']);
        const csEl = $('empContractSelect');
        if (csEl) {
            const cur = csEl.value || 'active';
            csEl.innerHTML = ro
                ? '<option value="active">Activ</option><option value="suspended">Suspendat (CM / CCC / CFP)</option><option value="ended">Încheiat</option>'
                : '<option value="active">Active</option><option value="suspended">Suspended (CM / CCC / CFP)</option><option value="ended">Ended</option>';
            csEl.value = cur;
        }
        syncSuspensionPanel();
    }

    async function loadEmployees() {
        const seq = ++app.empLoadSeq;
        const f = { ...app.empFilters };
        let nextEmps;
        if (app.backendOnline) {
            const p = new URLSearchParams();
            Object.entries(f).forEach(([k, v]) => { if (v) p.set(k, v); });
            const res = await apiJson(`/api/employees?${p.toString()}`);
            nextEmps = res.employees || [];
        } else {
            nextEmps = DEMO.listEmployees(f);
        }
        if (seq !== app.empLoadSeq) return;
        app.employees = nextEmps;
        renderEmployeesTable();
    }

    function renderEmployeesTable() {
        const tracks = app.dashboard?.tracks || [];
        const ro = app.lang === 'ro';
        const total = app.dashboard?.summary?.total_employees ?? app.employees.length;
        const hasFilter = Object.values(app.empFilters).some(Boolean);
        $('empFilterCountBadge').textContent = `${app.employees.length} / ${total}`;
        const clearBtn = $('clearEmpFiltersBtn');
        if (clearBtn) clearBtn.disabled = !hasFilter;
        const expFilteredBtn = $('exportFilteredXlsxBtn');
        if (expFilteredBtn) {
            expFilteredBtn.textContent = `${ro ? 'Descarcă Filtrați' : 'Export Filtered'} (${app.employees.length}) .xlsx`;
            expFilteredBtn.disabled = app.employees.length === 0;
        }
        const thead = $('employeesTableHead');
        thead.innerHTML = `<tr>
            <th scope="col">#</th>
            <th scope="col">${ro ? 'Nume' : 'Employee'}</th>
            <th scope="col">${ro ? 'Compartiment / Direcție' : 'Service / Division'}</th>
            <th scope="col">${ro ? 'CNP (Vârstă / Sex)' : 'National ID'}</th>
            ${tracks.map(t => `<th scope="col">${esc(trackName(t))}</th>`).join('')}
            <th scope="col">${ro ? 'Contract' : 'Contract'}</th>
            <th scope="col">${ro ? 'Acțiuni' : 'Actions'}</th>
        </tr>`;

        const tbody = $('employeesTableBody');
        tbody.innerHTML = '';
        if (!app.employees.length) {
            tbody.innerHTML = `<tr><td colspan="${6 + tracks.length}" class="muted">${ro ? 'Niciun salariat nu corespunde filtrelor.' : 'No employees match current filters.'}</td></tr>`;
            return;
        }

        app.employees.forEach((emp, idx) => {
            const tr = document.createElement('tr');
            if (emp.contract_status === 'ended') tr.classList.add('row-ended');
            const cnpInfo = emp.cnp_info || {};
            const cnpTxt = app.showFullCnp ? (emp.national_id || '—') : (cnpInfo.masked || '—');
            const ageSex = cnpInfo.age != null ? `${cnpInfo.age}y · ${cnpInfo.sex || '?'}` : '';
            const trackCells = tracks.map(trk => {
                const rec = (emp.records || {})[trk.slug];
                if (!rec) return '<td class="muted">—</td>';
                const condTag = rec.conditional ? ' <span class="badge badge-due_30">Cond.</span>' : '';
                return `<td>
                    <div><span class="badge badge-${esc(rec.state)}">${esc(stateLabel(rec.state))}</span>${condTag}</div>
                    <div class="small muted">${esc(rec.valid_until || '-')} (${rec.duration_months || '?'}m)</div>
                </td>`;
            }).join('');
            const cBadge = emp.contract_status === 'active' ? 'badge-valid' : (emp.contract_status === 'suspended' ? 'badge-suspended' : 'badge-ended');
            tr.innerHTML = `
                <td class="mono">${idx + 1}</td>
                <td>
                    <div class="strong">${esc(emp.full_name)}</div>
                    <div class="small muted emp-subline" title="${esc(emp.email || '')}">${esc(emp.job_title || '')}${emp.email ? ` · ${esc(emp.email)}` : ''}</div>
                </td>
                <td>
                    <div>${esc(emp.service_unit || '—')}</div>
                    <div class="small muted">${esc(emp.department || '')}</div>
                </td>
                <td>
                    <div class="mono">${esc(cnpTxt)}</div>
                    <div class="small muted">${esc(ageSex)}${emp.national_id && cnpInfo.valid_checksum === false ? ' · invalid' : ''}</div>
                </td>
                ${trackCells}
                <td>
                    <span class="badge ${cBadge}">${esc(contractLabel(emp.contract_status))}</span>
                    ${emp.suspension_info ? `<div class="small muted">${esc(formatSuspensionInfo(emp.suspension_info, app.lang))}</div>` : ''}
                </td>
                <td><button type="button" class="btn btn-outline btn-xs edit-emp-btn">${ro ? 'Editează' : 'Edit'}</button></td>`;
            tr.querySelector('.edit-emp-btn').addEventListener('click', () => openEmpDrawer(emp));
            tbody.appendChild(tr);
        });
    }

    function setOverlayOpen(isOpen, focusTarget = null) {
        const shell = document.querySelector('.app-shell');
        if (isOpen) {
            if (!shell?.inert) app.lastFocusedEl = document.activeElement;
            if (shell) shell.inert = true;
            if (focusTarget) requestAnimationFrame(() => focusTarget.focus());
        } else {
            if (shell) shell.inert = false;
            if (app.lastFocusedEl && typeof app.lastFocusedEl.focus === 'function') {
                app.lastFocusedEl.focus();
                app.lastFocusedEl = null;
            }
        }
    }

    function syncSuspensionPanel() {
        const st = $('empContractSelect').value;
        const panel = $('empSuspensionPanel');
        const fromWrap = $('empSuspFromWrap');
        const untilLbl = $('empSuspUntilLabel');
        const reasonLbl = $('empSuspReasonLabel');
        const reasonIn = $('empSuspReason');
        const titleEl = $('empSuspPanelTitle');
        const noteEl = $('empSuspPanelNote');
        const eyebrowEl = $('empDrawerEyebrow');
        if (!panel) return;
        const show = st === 'suspended' || st === 'ended';
        panel.classList.toggle('hidden', !show);
        panel.classList.toggle('panel-suspended', st === 'suspended');
        panel.classList.toggle('panel-ended', st === 'ended');
        if (titleEl) titleEl.textContent = st === 'ended' ? t('endPanelTitle') : t('suspPanelTitle');
        if (noteEl) noteEl.textContent = st === 'ended' ? t('endPanelNote') : t('suspPanelNote');
        if (eyebrowEl) {
            eyebrowEl.textContent = st === 'ended'
                ? t('drawerEyebrowEnded')
                : (st === 'suspended' ? t('drawerEyebrowSusp') : t('drawerEyebrow'));
        }
        if (fromWrap) fromWrap.classList.toggle('hidden', st === 'ended');
        if (untilLbl) untilLbl.textContent = st === 'ended' ? t('lblEndDate') : t('lblSuspUntil');
        if (reasonLbl) reasonLbl.textContent = st === 'ended' ? t('lblEndReasonOnly') : t('lblSuspReasonOnly');
        if (reasonIn) {
            reasonIn.setAttribute('list', st === 'ended' ? 'datalistEndedReasons' : 'datalistSuspReasons');
            reasonIn.placeholder = st === 'ended' ? t('phEndReason') : t('phSuspReason');
        }
    }

    function parseSuspensionInfoToFields(raw) {
        const s = String(raw || '').trim();
        if (!s) return { reason: '', fromIso: '', untilIso: '' };
        const colonIdx = s.indexOf(':');
        const reason = colonIdx >= 0 ? s.slice(0, colonIdx).trim() : s;
        const tail = colonIdx >= 0 ? s.slice(colonIdx + 1).trim() : '';
        const matches = tail.match(/\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[./-]\d{1,2}[./-]\d{4}/g) || [];
        const dates = matches.map(d => DEMO.parseDate(d)).filter(Boolean);
        let fromIso = '', untilIso = '';
        if (dates.length >= 2) {
            fromIso = dates[0];
            untilIso = dates[1];
        } else if (dates.length === 1) {
            if (/\b(din|from)\b/i.test(tail)) fromIso = dates[0];
            else untilIso = dates[0];
        }
        return { reason, fromIso, untilIso };
    }

    function buildSuspensionInfo(status, reason, fromIso, untilIso, lang) {
        if (status === 'active') return '';
        const ro = lang === 'ro';
        const fmt = iso => {
            if (!iso || !iso.includes('-')) return '';
            if (ro) {
                const [y, m, d] = iso.split('-');
                return `${d}.${m}.${y}`;
            }
            return iso;
        };
        const r = String(reason || '').trim() || (status === 'ended' ? (ro ? 'Încetare CIM' : 'Contract Ended') : (ro ? 'Suspendat' : 'Suspended'));
        if (status === 'ended') return untilIso ? `${r}: ${fmt(untilIso)}` : r;
        if (fromIso && untilIso) return `${r}: ${fmt(fromIso)} - ${fmt(untilIso)}`;
        if (untilIso) return `${r}: ${ro ? 'până la ' : 'until '}${fmt(untilIso)}`;
        if (fromIso) return `${r}: ${ro ? 'din ' : 'from '}${fmt(fromIso)}`;
        return r;
    }

    function handleNotesAutoDetect() {
        const notes = $('empNotesInput').value;
        const [st, info] = DEMO.parseContract(notes);
        const hintEl = $('empContractLiveHint');
        const ro = app.lang === 'ro';
        if (st !== 'active' && !app.empContractManual) {
            $('empContractSelect').value = st;
            syncSuspensionPanel();
            const parsed = parseSuspensionInfoToFields(info);
            if (!$('empSuspReason').value.trim() && parsed.reason) $('empSuspReason').value = parsed.reason;
            if (!$('empSuspFrom').value && parsed.fromIso) $('empSuspFrom').value = parsed.fromIso;
            if (!$('empSuspUntil').value && parsed.untilIso) $('empSuspUntil').value = parsed.untilIso;
            if (hintEl) {
                const tag = contractLabel(st);
                hintEl.textContent = ro
                    ? `Detectat automat din observații: ${tag}${info ? ` (${info})` : ''}`
                    : `Auto-detected from notes: ${tag}${info ? ` (${info})` : ''}`;
            }
        } else if (hintEl) {
            if (info && st === 'active') {
                hintEl.textContent = ro ? `Detectat din observații: Activ (${info})` : `Detected from notes: Active (${info})`;
            } else {
                hintEl.textContent = '';
            }
        }
    }

    function openEmpDrawer(emp = null) {
        $('empEditId').value = emp ? emp.id : '';
        $('empDrawerTitle').textContent = emp ? t('drawerEditEmp') : t('drawerAddEmp');
        $('deleteEmpBtn').classList.toggle('hidden', !emp);
        $('empNameInput').value = emp?.full_name || '';
        $('empCnpInput').value = emp?.national_id || '';
        $('empUnitInput').value = emp?.service_unit || '';
        $('empDeptInput').value = emp?.department || '';
        $('empRoleInput').value = emp?.job_title || '';
        $('empContractSelect').value = emp?.contract_status || 'active';
        app.empContractManual = Boolean(emp && emp.contract_status && emp.contract_status !== 'active');
        const parsedSusp = parseSuspensionInfoToFields(emp?.suspension_info || '');
        $('empSuspReason').value = parsedSusp.reason;
        $('empSuspFrom').value = parsedSusp.fromIso;
        $('empSuspUntil').value = parsedSusp.untilIso;
        syncSuspensionPanel();
        $('empEmailInput').value = emp?.email || '';
        $('empPhoneInput').value = emp?.phone || '';
        $('empNotesInput').value = emp?.notes || '';
        if ($('empContractLiveHint')) $('empContractLiveHint').textContent = '';
        updateCnpHint();

        const container = $('empTrackFields');
        container.innerHTML = '';
        (app.dashboard?.tracks || []).forEach(tr => {
            const rec = emp?.records?.[tr.slug] || {};
            const card = document.createElement('div');
            card.className = 'track-edit-card';
            card.dataset.slug = tr.slug;
            const tLabel = trackName(tr);
            card.innerHTML = `
                <div class="strong">${esc(tLabel)}</div>
                <div class="form-row-2">
                    <div class="field"><span class="field-label">${app.lang === 'ro' ? 'Ultima Fișă' : 'Exam Date'}</span><input type="date" name="tf_${esc(tr.slug)}_exam" aria-label="${esc(tLabel)} exam date" class="input input-sm tf-exam" value="${esc(rec.exam_date || '')}"></div>
                    <div class="field"><span class="field-label">${app.lang === 'ro' ? 'Durată (luni)' : 'Duration (mo)'}</span><input type="number" min="1" max="120" name="tf_${esc(tr.slug)}_dur" aria-label="${esc(tLabel)} duration months" class="input input-sm tf-dur" value="${esc(rec.duration_months || (tr.slug === 'occupational_health' ? 12 : ''))}"></div>
                    <div class="field"><span class="field-label">${app.lang === 'ro' ? 'Valid până la' : 'Valid Until'}</span><input type="date" name="tf_${esc(tr.slug)}_valid" aria-label="${esc(tLabel)} valid until" class="input input-sm tf-valid" value="${esc(rec.valid_until || '')}"></div>
                    <div class="field"><span class="field-label">${app.lang === 'ro' ? 'Programare' : 'Scheduled Date'}</span><input type="date" name="tf_${esc(tr.slug)}_sched" aria-label="${esc(tLabel)} scheduled date" class="input input-sm tf-sched" value="${esc(rec.scheduled_date || '')}"></div>
                </div>
                ${tr.has_conditional ? `<label class="checkbox-label"><input type="checkbox" name="tf_${esc(tr.slug)}_cond" class="tf-cond" ${rec.conditional ? 'checked' : ''}><span>${app.lang === 'ro' ? 'Apt condiționat (Cond. = Da)' : 'Conditional clearance'}</span></label>` : ''}`;
            const exIn = card.querySelector('.tf-exam');
            const duIn = card.querySelector('.tf-dur');
            const vaIn = card.querySelector('.tf-valid');
            const recalc = () => {
                const dur = parseInt(duIn.value, 10);
                if (exIn.value && dur > 0) vaIn.value = DEMO.addMonths(exIn.value, dur) || vaIn.value;
            };
            exIn.addEventListener('change', recalc);
            duIn.addEventListener('input', recalc);
            container.appendChild(card);
        });

        $('empDrawerBackdrop').classList.remove('hidden');
        $('empDrawer').classList.remove('hidden');
        setOverlayOpen(true, $('empNameInput'));
    }

    function closeEmpDrawer() {
        $('empDrawerBackdrop').classList.add('hidden');
        $('empDrawer').classList.add('hidden');
        setOverlayOpen(false);
    }

    function updateCnpHint() {
        const info = DEMO.parseCnp($('empCnpInput').value);
        if (!info.digits) { $('empCnpLiveHint').textContent = ''; return; }
        if (info.digits.length !== 13) { $('empCnpLiveHint').textContent = `${info.digits.length}/13 digits`; return; }
        $('empCnpLiveHint').textContent = info.valid_checksum
            ? `✓ ${info.sex || '?'} · ${info.age ?? '?'}y (${info.birth_date || '?'})`
            : 'Invalid CNP checksum';
    }

    function renderCampaignSelector() {
        const sel = $('campaignSelect');
        const camps = app.dashboard?.campaigns || [];
        sel.innerHTML = camps.map(c => `<option value="${c.id}">${esc(c.name)} (${c.counts?.total || 0})</option>`).join('');
        if (app.activeCampaignId) sel.value = String(app.activeCampaignId);
        const has = camps.length > 0;
        ['campApplyFaBtn', 'campDeleteBtn', 'expTrackerBtn', 'expSignoffMultiBtn', 'expSplitZipBtn', 'expEmlZipBtn', 'dispatchDlEmlBtn', 'dispatchSendSmtpBtn'].forEach(id => {
            $(id).disabled = !has;
        });
    }

    async function loadCampaignDetails() {
        if (!app.activeCampaignId) {
            app.activeCampaign = null;
            renderCampaignTable();
            await renderDispatchPreviews();
            return;
        }
        if (app.backendOnline) {
            const res = await apiJson(`/api/campaigns/${app.activeCampaignId}`);
            app.activeCampaign = res.campaign;
        } else {
            app.activeCampaign = DEMO.getCampaign(app.activeCampaignId);
        }
        renderCampaignTable();
        await renderDispatchPreviews();
    }

    function renderCampaignTable() {
        const camp = app.activeCampaign;
        const tbody = $('campaignItemsBody');
        const strip = $('campaignMetaStrip');
        tbody.innerHTML = '';
        if (!camp) {
            strip.textContent = app.lang === 'ro' ? 'Niciun ciclu de programare selectat.' : 'No scheduling cycle selected.';
            return;
        }
        const trk = (app.dashboard?.tracks || []).find(t => t.slug === camp.track_slug) || { label_en: camp.track_slug, label_ro: camp.track_slug };
        const faOk = camp.items.filter(x => x.fa_status === 'fa_ok').length;
        const readyApply = camp.items.filter(x => x.fa_status === 'fa_ok' && !x.applied_to_master).length;
        strip.innerHTML = `
            <span><strong>${esc(trackName(trk))}</strong></span>
            <span>${esc(camp.date_from)} → ${esc(camp.date_to)}</span>
            <span>${camp.items.length} ${app.lang === 'ro' ? 'salariați' : 'staff'}</span>
            <span class="badge badge-fa_ok">${faOk} FA</span>
            ${readyApply ? `<span class="badge badge-due_30">${readyApply} ${app.lang === 'ro' ? 'neaplicate în Master' : 'ready to apply to Master'}</span>` : ''}`;

        camp.items.forEach((it, idx) => {
            const tr = document.createElement('tr');
            const faOpts = FA_KEYS.map(k => `<option value="${k}"${it.fa_status === k ? ' selected' : ''}>${esc(faLabel(k))}</option>`).join('');
            const selCls = it.fa_status === 'fa_ok' ? 'fa-select-fa_ok' : '';
            tr.innerHTML = `
                <td class="mono">${idx + 1}</td>
                <td class="strong">${esc(it.full_name)}</td>
                <td>${esc(it.service_unit)}</td>
                <td class="mono">${esc(it.snapshot_exam_date || '-')}</td>
                <td>${it.snapshot_duration || '-'}m</td>
                <td><span class="badge badge-${esc(it.state)}">${esc(it.snapshot_valid_until || '-')}</span></td>
                <td><input type="date" name="camp_sched_${it.id}" aria-label="Scheduled date for ${esc(it.full_name)}" class="input input-sm item-sched" value="${esc(it.scheduled_date || '')}"></td>
                <td>
                    <select name="camp_fa_${it.id}" aria-label="FA status for ${esc(it.full_name)}" class="input input-sm item-fa ${selCls}">${faOpts}</select>
                    ${it.applied_to_master ? `<span class="small muted">✓ Master</span>` : ''}
                </td>
                <td><input type="text" name="camp_note_${it.id}" aria-label="FA note for ${esc(it.full_name)}" class="input input-sm item-note" value="${esc(it.fa_note || '')}" placeholder="..."></td>`;

            const updateItem = (patch) => runSafe(async () => {
                if (app.backendOnline) {
                    const res = await apiJson(`/api/campaigns/${camp.id}/items/${it.id}`, { method: 'PUT', body: JSON.stringify(patch) });
                    app.activeCampaign = res.campaign;
                } else {
                    app.activeCampaign = DEMO.updateCampaignItem(camp.id, it.id, patch);
                }
                if (patch.fa_status) {
                    const s = tr.querySelector('.item-fa');
                    s.classList.toggle('fa-select-fa_ok', patch.fa_status === 'fa_ok');
                }
            });
            tr.querySelector('.item-sched').addEventListener('change', ev => updateItem({ scheduled_date: ev.target.value }));
            tr.querySelector('.item-fa').addEventListener('change', ev => updateItem({ fa_status: ev.target.value }));
            tr.querySelector('.item-note').addEventListener('change', ev => updateItem({ fa_note: ev.target.value }));
            tbody.appendChild(tr);
        });
    }

    async function runImportPreview({ file = null, sampleKind = '', sheetName = '' }) {
        try {
            let preview;
            if (app.backendOnline) {
                const body = { sheet_name: sheetName || undefined };
                if (sampleKind) {
                    body.sample_kind = sampleKind;
                    app.importPayload = { sample_kind: sampleKind };
                } else if (file) {
                    const b64 = await new Promise((res, rej) => {
                        const fr = new FileReader();
                        fr.onload = () => res(String(fr.result));
                        fr.onerror = rej;
                        fr.readAsDataURL(file);
                    });
                    body.filename = file.name;
                    body.content_b64 = b64;
                    app.importPayload = { filename: file.name, content_b64: b64 };
                } else if (app.importPayload) {
                    Object.assign(body, app.importPayload);
                }
                preview = await apiJson('/api/import/preview', { method: 'POST', body: JSON.stringify(body) });
            } else {
                if (sampleKind) {
                    app.importPayload = { sampleKind };
                    preview = await DEMO.previewImport({ sampleKind });
                } else if (file) {
                    const ab = await file.arrayBuffer();
                    app.importPayload = { filename: file.name, arrayBuffer: ab };
                    preview = await DEMO.previewImport({ filename: file.name, arrayBuffer: ab, sheetName });
                } else if (app.importPayload) {
                    preview = await DEMO.previewImport({ ...app.importPayload, sheetName });
                }
            }
            app.importPreview = preview;
            renderImportPreview();
        } catch (err) {
            showToast(err.message, 'err');
        }
    }

    function renderImportPreview() {
        const p = app.importPreview;
        if (!p) return;
        $('importPreviewSection').classList.remove('hidden');
        $('importFileMeta').textContent = `${p.filename} · ${p.row_count} rows · ${p.detected_tracks.length} track(s) detected`;

        // Hygiene strip
        const h = p.hygiene || {};
        $('importHygieneStrip').innerHTML = [
            `<span class="badge badge-valid">${h.imported_rows || 0} valid rows</span>`,
            `<span class="badge badge-due_60">${h.dates_parsed || 0} dates parsed</span>`,
            `<span class="badge ${h.whitespace_fixes ? 'badge-due_30' : 'badge-pending'}">${h.whitespace_fixes || 0} whitespace fixes</span>`,
            h.duplicate_units_merged ? `<span class="badge badge-due_30">${h.duplicate_units_merged} dup unit(s) merged</span>` : '',
            h.valid_cnps ? `<span class="badge badge-valid">${h.valid_cnps} valid CNPs</span>` : ''
        ].filter(Boolean).join('');

        // Sheet / table picker
        const sources = p.sheets?.length ? p.sheets : (p.tables || []);
        const shSel = $('importSheetSelect');
        shSel.classList.toggle('hidden', sources.length <= 1);
        shSel.innerHTML = sources.map(s => `<option value="${esc(s)}"${s === p.selected_source ? ' selected' : ''}>${esc(s)}</option>`).join('');

        // Saved presets selector
        const prSel = $('importSavedPresetSelect');
        prSel.innerHTML = `<option value="">${app.lang === 'ro' ? 'Profil Mapare: Auto-Detectat' : 'Mapping Preset: Auto-Detected'}</option>` +
            app.presets.map(pr => `<option value="${pr.id}">${esc(pr.name)}</option>`).join('');

        // Build target field options dynamically from detected tracks + identity fields
        const identityOpts = [
            ['ignore', '— Ignore / Skip'],
            ['full_name', 'Identity: Full Name (Nume)'],
            ['service_unit', 'Identity: Service Unit (Compartiment)'],
            ['department', 'Identity: Division (Departament)'],
            ['job_title', 'Identity: Job Title (Functie)'],
            ['national_id', 'Identity: CNP / National ID'],
            ['email', 'Identity: Email (Mail)'],
            ['phone', 'Identity: Phone (Tel.)'],
            ['notes', 'Identity: Notes / Suspension (Observatii)']
        ];
        const trackOpts = [];
        const trackBySlug = new Map();
        (app.dashboard?.tracks || []).forEach(tr => { trackBySlug.set(tr.slug, tr); });
        (p.detected_tracks || []).forEach(tr => {
            if (!trackBySlug.has(tr.slug)) trackBySlug.set(tr.slug, tr);
        });
        const mergedTracks = [...trackBySlug.values()];
        p.all_tracks = mergedTracks;
        mergedTracks.forEach(tr => {
            const lbl = trackName(tr);
            trackOpts.push([`track.${tr.slug}.exam_date`, `Track [${lbl}]: Exam Date`]);
            trackOpts.push([`track.${tr.slug}.duration_months`, `Track [${lbl}]: Duration (Months)`]);
            trackOpts.push([`track.${tr.slug}.valid_until`, `Track [${lbl}]: Valid Until Date`]);
            trackOpts.push([`track.${tr.slug}.conditional`, `Track [${lbl}]: Conditional (Cond.)`]);
            trackOpts.push([`track.${tr.slug}.scheduled_date`, `Track [${lbl}]: Scheduled (Programare)`]);
        });
        const allOpts = [...identityOpts, ...trackOpts];

        const tbody = $('importMappingBody');
        tbody.innerHTML = '';
        const seenHdrs = new Set();
        p.columns.forEach(col => {
            const isDupHdr = seenHdrs.has(col.header.trim().toLowerCase());
            seenHdrs.add(col.header.trim().toLowerCase());
            const tr = document.createElement('tr');
            const optsHtml = allOpts.map(([val, lbl]) => `<option value="${esc(val)}"${col.target_field === val ? ' selected' : ''}>${esc(lbl)}</option>`).join('');
            const badgeCls = col.confidence === 'high' ? 'badge-valid' : (col.confidence === 'sniffed' ? 'badge-due_60' : 'badge-pending');
            tr.innerHTML = `
                <td class="mono">${col.index + 1}</td>
                <td class="strong">${esc(col.header)}</td>
                <td class="small muted">${esc((col.samples || []).join(' · ') || '—')}</td>
                <td>
                    <span class="badge ${badgeCls}">${esc(col.confidence.toUpperCase())}</span>
                    ${isDupHdr ? '<span class="badge badge-due_30">DUP PAIR RESOLVED</span>' : ''}
                </td>
                <td><select name="import_map_${col.index}" aria-label="Target field for column ${esc(col.header)}" class="input input-sm col-map-sel">${optsHtml}</select></td>`;
            tr.querySelector('.col-map-sel').addEventListener('change', ev => {
                col.target_field = ev.target.value;
            });
            tbody.appendChild(tr);
        });
    }

    function collectContactsFromDom() {
        return [...document.querySelectorAll('#contactsTableBody tr')].map(tr => ({
            service_unit: tr.dataset.unit,
            manager_name: tr.querySelector('.ct-name').value.trim(),
            manager_email: tr.querySelector('.ct-email').value.trim(),
            extra_recipients: Array.isArray(tr._extraRecipients) ? tr._extraRecipients : []
        }));
    }

    async function persistContactsNow(toastMsg = null) {
        const list = collectContactsFromDom();
        if (app.backendOnline) {
            const res = await apiJson('/api/contacts', { method: 'PUT', body: JSON.stringify({ contacts: list }) });
            if (app.dashboard && res.contacts) app.dashboard.contacts = res.contacts;
        } else {
            DEMO.saveContacts(list);
            if (app.dashboard) app.dashboard = DEMO.getDashboard();
        }
        if (toastMsg) showToast(toastMsg);
        await renderDispatchPreviews();
    }

    function renderContacts(contacts) {
        const ro = app.lang === 'ro';
        const banner = $('smtpStatusBanner');
        banner.classList.toggle('smtp-ok', Boolean(app.backendOnline && app.smtp.configured));
        if (!app.backendOnline) {
            banner.textContent = ro
                ? 'Static Browser Demo: poți edita contactele și descărca draft-uri Outlook (.eml .zip) cu fișierele Excel pe servicii deja atașate. Trimiterea automată SMTP necesită rularea serverului local cu .env configurat.'
                : 'Static Browser Demo: edit unit emails and download Outlook .eml drafts (.zip) with per-service Excel sheets pre-attached. Live SMTP requires running python app.py with .env configured.';
        } else if (app.smtp.configured) {
            banner.textContent = `✓ SMTP Ready (${app.smtp.host} · ${app.smtp.from_email})`;
        } else {
            banner.textContent = ro
                ? 'SMTP neconfigurat în .env — folosește butonul "Draft-uri Outlook (.eml .zip)" pentru deschidere instant în Outlook cu atașamentele Excel deja incluse.'
                : 'SMTP not configured in .env — download ready-to-send Outlook .eml drafts (.zip) with per-service Excel sheets pre-attached.';
        }
        $('dispatchSendSmtpBtn').disabled = !app.backendOnline || !app.smtp.configured || !app.activeCampaignId;

        const tbody = $('contactsTableBody');
        tbody.innerHTML = '';
        (contacts || []).forEach((c, cIdx) => {
            const tr = document.createElement('tr');
            tr.dataset.unit = c.service_unit;
            tr._extraRecipients = Array.isArray(c.extra_recipients) ? c.extra_recipients.map(x => ({ name: x.name || '', email: x.email || '' })) : [];
            const unitEmps = (app.dashboard?.unit_employees || {})[c.service_unit] || [];
            const empOpts = [`<option value="">${esc(t('phPickUnitEmp'))}</option>`]
                .concat(unitEmps.map((ue, uIdx) => `<option value="${uIdx}">${esc(ue.full_name)}${ue.email ? ` (${esc(ue.email)})` : (ro ? ' — fără email' : ' — no email')}</option>`))
                .join('');

            tr.innerHTML = `
                <td class="strong">${esc(c.service_unit)}</td>
                <td><input type="text" name="ct_name_${cIdx}" aria-label="Manager name for ${esc(c.service_unit)}" class="input input-sm ct-name" value="${esc(c.manager_name || '')}"></td>
                <td><input type="email" name="ct_email_${cIdx}" aria-label="Manager email for ${esc(c.service_unit)}" class="input input-sm ct-email" value="${esc(c.manager_email || '')}"></td>
                <td>
                    <div class="recip-cell">
                        <div class="recip-chips"></div>
                        <button type="button" class="btn btn-outline btn-xs toggle-recip-btn">${esc(t('btnAddRecipient'))}</button>
                        <div class="recip-adder hidden">
                            <select name="recip_pick_${cIdx}" aria-label="Pick employee from ${esc(c.service_unit)}" class="input input-sm recip-pick">${empOpts}</select>
                            <div class="recip-adder-row">
                                <input type="text" name="recip_name_${cIdx}" aria-label="Recipient name for ${esc(c.service_unit)}" class="input input-sm recip-in-name" placeholder="${esc(t('phRecipName'))}">
                                <input type="email" name="recip_email_${cIdx}" aria-label="Recipient email for ${esc(c.service_unit)}" class="input input-sm recip-in-email" placeholder="${esc(t('phRecipEmail'))}">
                                <button type="button" class="btn btn-primary btn-xs recip-add-confirm">${esc(t('btnAdd'))}</button>
                            </div>
                        </div>
                    </div>
                </td>
                <td><button type="button" class="btn btn-danger-outline btn-xs del-ct-btn" aria-label="${ro ? 'Șterge serviciul' : 'Remove unit'} ${esc(c.service_unit)}" title="${ro ? 'Șterge serviciul' : 'Remove unit'}">✕</button></td>`;

            const chipsEl = tr.querySelector('.recip-chips');
            const adderEl = tr.querySelector('.recip-adder');
            const pickSel = tr.querySelector('.recip-pick');
            const nameIn = tr.querySelector('.recip-in-name');
            const emailIn = tr.querySelector('.recip-in-email');

            const renderRecipChips = () => {
                chipsEl.innerHTML = '';
                tr._extraRecipients.forEach((rec, rIdx) => {
                    const chip = document.createElement('span');
                    chip.className = 'recip-chip';
                    const lbl = rec.name ? `${rec.name} <${rec.email}>` : rec.email;
                    chip.innerHTML = `<span class="recip-chip-txt" title="${esc(lbl)}">${esc(lbl)}</span><button type="button" class="recip-chip-del" aria-label="Remove ${esc(rec.email)}">×</button>`;
                    chip.querySelector('.recip-chip-del').addEventListener('click', () => runSafe(async () => {
                        tr._extraRecipients.splice(rIdx, 1);
                        renderRecipChips();
                        await persistContactsNow(ro ? `Destinatar eliminat din ${c.service_unit}.` : `Removed recipient from ${c.service_unit}.`);
                    }));
                    chipsEl.appendChild(chip);
                });
            };
            renderRecipChips();

            tr.querySelector('.toggle-recip-btn').addEventListener('click', () => {
                adderEl.classList.toggle('hidden');
                if (!adderEl.classList.contains('hidden')) pickSel.focus();
            });
            pickSel.addEventListener('change', () => {
                const idx = pickSel.value === '' ? -1 : Number(pickSel.value);
                const chosen = idx >= 0 ? unitEmps[idx] : null;
                if (chosen) {
                    nameIn.value = chosen.full_name || '';
                    emailIn.value = chosen.email || '';
                    if (!emailIn.value) emailIn.focus();
                }
            });

            const addRecipient = () => runSafe(async () => {
                const emailVal = emailIn.value.trim();
                const nameVal = nameIn.value.trim();
                if (!emailVal || !emailVal.includes('@')) {
                    showToast(ro ? 'Introdu o adresă de email validă pentru destinatar.' : 'Enter a valid recipient email address.', 'err');
                    emailIn.focus();
                    return;
                }
                const exists = tr._extraRecipients.some(x => x.email.toLowerCase() === emailVal.toLowerCase());
                if (exists) {
                    showToast(ro ? 'Această adresă de email este deja adăugată.' : 'This email address is already added.', 'err');
                    return;
                }
                tr._extraRecipients.push({ name: nameVal, email: emailVal });
                pickSel.value = '';
                nameIn.value = '';
                emailIn.value = '';
                renderRecipChips();
                await persistContactsNow(ro ? `Destinatar adăugat la ${c.service_unit}.` : `Added recipient to ${c.service_unit}.`);
            });
            tr.querySelector('.recip-add-confirm').addEventListener('click', addRecipient);
            emailIn.addEventListener('keydown', ev => {
                if (ev.key === 'Enter') {
                    ev.preventDefault();
                    addRecipient();
                }
            });

            tr.querySelector('.del-ct-btn').addEventListener('click', () => runSafe(async () => {
                if (app.backendOnline) await apiJson(`/api/contacts/${encodeURIComponent(c.service_unit)}`, { method: 'DELETE' });
                else DEMO.deleteContact(c.service_unit);
                showToast(ro ? `Serviciul "${c.service_unit}" a fost șters.` : `Removed "${c.service_unit}".`);
                await refreshWorkspace();
            }));
            tbody.appendChild(tr);
        });
    }

    function insertTokenIntoField(fieldEl, token) {
        if (!fieldEl) return;
        const start = fieldEl.selectionStart ?? fieldEl.value.length;
        const end = fieldEl.selectionEnd ?? start;
        const val = fieldEl.value || '';
        fieldEl.value = `${val.slice(0, start)}${token}${val.slice(end)}`;
        fieldEl.focus();
        const caret = start + token.length;
        fieldEl.setSelectionRange(caret, caret);
    }

    function renderEmailVarChips(variables) {
        const host = $('emailVarChips');
        if (!host) return;
        host.innerHTML = '';
        (variables || []).forEach(v => {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'var-chip';
            const tok = app.lang === 'ro' ? v.token : (v.alias || v.token);
            btn.textContent = tok;
            btn.title = app.lang === 'ro' ? (v.label_ro || v.token) : (v.label_en || v.alias);
            btn.addEventListener('click', () => {
                const target = $(app.emailTemplateFocusId) || $('globalEmailBody');
                insertTokenIntoField(target, tok);
            });
            host.appendChild(btn);
        });
    }

    async function loadEmailTemplateEditor() {
        const meta = app.backendOnline
            ? await apiJson(`/api/email-templates?lang=${app.lang}&campaign_id=${app.activeCampaignId || ''}`)
            : DEMO.getEmailTemplates(app.lang, app.activeCampaignId);
        app.emailTemplatesMeta = meta;
        renderEmailVarChips(meta.variables || []);
        const subj = meta.global?.is_custom && meta.global.subject ? meta.global.subject : (meta.default?.subject || '');
        const body = meta.global?.is_custom && meta.global.body ? meta.global.body : (meta.default?.body || '');
        if ($('globalEmailSubject')) $('globalEmailSubject').value = subj;
        if ($('globalEmailBody')) $('globalEmailBody').value = body;
    }

    async function renderDispatchPreviews() {
        await loadEmailTemplateEditor();
        const grid = $('dispatchPreviewGrid');
        grid.innerHTML = '';
        if (!app.activeCampaignId) {
            $('dispatchCycleName').textContent = '—';
            return;
        }
        $('dispatchCycleName').textContent = app.activeCampaign?.name || `Cycle #${app.activeCampaignId}`;
        let previews = [];
        if (app.backendOnline) {
            const res = await apiJson(`/api/campaigns/${app.activeCampaignId}/dispatch-preview?lang=${app.lang}`);
            previews = res.previews || [];
        } else {
            previews = DEMO.dispatchPreview(app.activeCampaignId, app.lang);
        }
        const ro = app.lang === 'ro';
        const varHints = (app.emailTemplatesMeta?.variables || []).slice(0, 6).map(v => ro ? v.token : (v.alias || v.token));
        previews.forEach(p => {
            const card = document.createElement('div');
            card.className = 'dispatch-card';
            const statusBadge = p.is_custom
                ? `<span class="badge badge-due_30">${ro ? 'Personalizat' : 'Custom Draft'}</span>`
                : `<span class="badge badge-due_60">${ro ? 'Șablon Global' : 'Global Template'}</span>`;
            const recipBadge = (p.recipient_count || 1) > 1
                ? `<span class="badge badge-valid">${p.recipient_count} ${ro ? 'destinatari' : 'recipients'}</span>`
                : '';
            const toLine = p.to_emails || p.manager_email || '—';
            card.innerHTML = `
                <div class="toolbar-row">
                    <strong>${esc(p.service_unit)}</strong>
                    <div class="btn-group wrap">
                        ${statusBadge}
                        ${recipBadge}
                        <span class="badge badge-pending">${p.count} · ${esc(p.attachment)}</span>
                        <button type="button" class="btn btn-outline btn-xs toggle-draft-edit-btn">${ro ? 'Editează Draft' : 'Edit Draft'}</button>
                    </div>
                </div>
                <div class="small muted">To: ${esc(toLine)}${p.manager_name ? ` (${esc(p.manager_name)})` : ''}</div>
                <div class="small strong">${esc(p.subject)}</div>
                <pre class="dispatch-body-preview">${esc(p.body)}</pre>
                <div class="dispatch-edit-panel hidden">
                    <div class="var-chips ov-chips"></div>
                    <div class="field">
                        <span class="field-label">${ro ? 'Subiect (acest compartiment)' : 'Subject (this unit)'}</span>
                        <input type="text" name="ov_subj_${esc(p.service_unit)}" aria-label="Custom subject for ${esc(p.service_unit)}" class="input input-sm ov-subj">
                    </div>
                    <div class="field">
                        <span class="field-label">${ro ? 'Conținut Email (acest compartiment)' : 'Body (this unit)'}</span>
                        <textarea name="ov_body_${esc(p.service_unit)}" aria-label="Custom body for ${esc(p.service_unit)}" class="input template-textarea ov-body" rows="6"></textarea>
                    </div>
                    <div class="toolbar-row">
                        <button type="button" class="btn btn-ghost btn-xs revert-draft-btn"${p.is_custom ? '' : ' disabled'}>${ro ? 'Revino la Global' : 'Revert to Global'}</button>
                        <div class="btn-group">
                            <button type="button" class="btn btn-outline btn-xs cancel-draft-btn">${ro ? 'Anulează' : 'Cancel'}</button>
                            <button type="button" class="btn btn-primary btn-xs save-draft-btn">${ro ? 'Salvează Draft' : 'Save Draft'}</button>
                        </div>
                    </div>
                </div>`;
            const panel = card.querySelector('.dispatch-edit-panel');
            const subjIn = card.querySelector('.ov-subj');
            const bodyIn = card.querySelector('.ov-body');
            subjIn.value = p.raw_subject || p.subject;
            bodyIn.value = p.raw_body || p.body;
            let lastOvField = bodyIn;
            subjIn.addEventListener('focus', () => { lastOvField = subjIn; });
            bodyIn.addEventListener('focus', () => { lastOvField = bodyIn; });
            const chipBox = card.querySelector('.ov-chips');
            varHints.forEach(tok => {
                const cBtn = document.createElement('button');
                cBtn.type = 'button';
                cBtn.className = 'var-chip';
                cBtn.textContent = tok;
                cBtn.addEventListener('click', () => insertTokenIntoField(lastOvField, tok));
                chipBox.appendChild(cBtn);
            });
            card.querySelector('.toggle-draft-edit-btn').addEventListener('click', () => {
                panel.classList.toggle('hidden');
            });
            card.querySelector('.cancel-draft-btn').addEventListener('click', () => {
                subjIn.value = p.raw_subject || p.subject;
                bodyIn.value = p.raw_body || p.body;
                panel.classList.add('hidden');
            });
            card.querySelector('.save-draft-btn').addEventListener('click', () => runSafe(async () => {
                const payload = { lang: app.lang, service_unit: p.service_unit, subject: subjIn.value, body: bodyIn.value, reset: false };
                if (app.backendOnline) {
                    await apiJson(`/api/campaigns/${app.activeCampaignId}/email-draft`, { method: 'PUT', body: JSON.stringify(payload) });
                } else {
                    DEMO.saveServiceEmailOverride(app.activeCampaignId, app.lang, p.service_unit, subjIn.value, bodyIn.value, false);
                }
                showToast(ro ? `Draft salvat pentru ${p.service_unit}.` : `Saved custom draft for ${p.service_unit}.`);
                await renderDispatchPreviews();
            }));
            card.querySelector('.revert-draft-btn').addEventListener('click', () => runSafe(async () => {
                const payload = { lang: app.lang, service_unit: p.service_unit, subject: '', body: '', reset: true };
                if (app.backendOnline) {
                    await apiJson(`/api/campaigns/${app.activeCampaignId}/email-draft`, { method: 'PUT', body: JSON.stringify(payload) });
                } else {
                    DEMO.saveServiceEmailOverride(app.activeCampaignId, app.lang, p.service_unit, '', '', true);
                }
                showToast(ro ? `Draftul pentru ${p.service_unit} a revenit la șablonul global.` : `Reverted ${p.service_unit} draft to global template.`);
                await renderDispatchPreviews();
            }));
            grid.appendChild(card);
        });
    }

    function renderTracksManage(tracks) {
        const host = $('tracksManageList');
        host.innerHTML = '';
        const ro = app.lang === 'ro';
        tracks.forEach(tr => {
            const row = document.createElement('div');
            row.className = 'track-manage-card';
            const primary = ro ? (tr.label_ro || tr.label_en) : (tr.label_en || tr.slug);
            const secondary = ro ? (tr.label_en || '') : (tr.label_ro || '');
            row.innerHTML = `
                <div class="toolbar-row">
                    <div>
                        <div class="strong"><span class="status-dot" style="background:${safeHexColor(tr.color)};margin-right:7px;"></span>${esc(primary)}</div>
                        ${secondary ? `<div class="small muted">${esc(secondary)}</div>` : ''}
                        <div class="small muted mono">${esc(tr.slug)}</div>
                    </div>
                    <span class="badge badge-due_60">${tr.has_conditional ? (ro ? 'Suportă Cond.' : 'Conditional supported') : (ro ? 'Valabilitate standard' : 'Standard validity')}</span>
                </div>
                <button type="button" class="btn btn-danger-soft btn-xs btn-block del-trk-btn">${t('btnDelete')}</button>`;
            row.querySelector('.del-trk-btn').addEventListener('click', () => runSafe(async () => {
                const msg = ro ? `Ștergi categoria "${primary}" și înregistrările asociate?` : `Delete compliance track "${primary}" and its records?`;
                if (!window.confirm(msg)) return;
                if (app.backendOnline) await apiJson(`/api/tracks/${encodeURIComponent(tr.slug)}`, { method: 'DELETE' });
                else DEMO.deleteTrack(tr.slug);
                await refreshWorkspace();
            }));
            host.appendChild(row);
        });
    }

    function renderAuditLog(entries) {
        const host = $('auditLogList');
        host.innerHTML = '';
        const list = entries || [];
        $('undoLastBtn').disabled = !list.some(e => e.can_undo);
        list.forEach(e => {
            const dt = new Date(e.ts * 1000).toLocaleString();
            const row = document.createElement('div');
            row.className = 'audit-row';
            const undoBtn = e.can_undo
                ? `<button type="button" class="btn btn-outline btn-xs undo-entry-btn">${app.lang === 'ro' ? '↶ Anulează' : '↶ Undo'}</button>`
                : '';
            row.innerHTML = `
                <div class="toolbar-row">
                    <div class="btn-group">
                        <span class="badge badge-due_60">${esc(e.action)}</span>
                        <span class="small muted">${esc(dt)}</span>
                    </div>
                    ${undoBtn}
                </div>
                <div style="margin-top:4px;">${esc(e.summary)}</div>`;
            const btn = row.querySelector('.undo-entry-btn');
            if (btn) {
                btn.addEventListener('click', () => handleUndo(e.id));
            }
            host.appendChild(row);
        });
    }

    async function handleUndo(auditId = null) {
        try {
            const res = app.backendOnline
                ? await apiJson(auditId ? `/api/audit/${auditId}/undo` : '/api/audit/undo', { method: 'POST', body: '{}' })
                : { undone: DEMO.undo(auditId) };
            const msg = res.undone?.undone_summary || '';
            showToast(app.lang === 'ro' ? `Acțiune anulată (${msg}).` : `Reverted (${msg}).`);
            await refreshWorkspace();
        } catch (err) {
            showToast(err.message, 'err');
        }
    }

    function syncCampaignDefaultName() {
        if (app.campNameManual) return;
        const trkSel = $('campTrackSelect');
        const trkName = trkSel.options[trkSel.selectedIndex]?.text || 'Compliance';
        const f = ($('campFromInput').value || '').slice(0, 7);
        const t = ($('campToInput').value || '').slice(0, 7);
        $('campNameInput').value = `${trkName} (${f} -> ${t})`;
    }

    async function updateCampaignMatchPreview() {
        const payload = {
            track_slug: $('campTrackSelect').value,
            date_from: $('campFromInput').value,
            date_to: $('campToInput').value,
            include_overdue: $('campIncludeOverdue').checked,
            exclude_inactive: $('campExcludeInactive').checked
        };
        const res = app.backendOnline
            ? await apiJson('/api/campaigns/preview', { method: 'POST', body: JSON.stringify(payload) })
            : DEMO.previewCampaign(payload);
        const ro = app.lang === 'ro';
        const trkSel = $('campTrackSelect');
        const trkName = trkSel?.options[trkSel.selectedIndex]?.text || '';
        const incOv = payload.include_overdue
            ? (ro ? 'expirările anterioare incluse' : 'overdue included')
            : (ro ? 'expirările anterioare excluse' : 'overdue excluded');
        const excIn = payload.exclude_inactive
            ? (ro ? 'suspendați/încheiați excluși' : 'suspended/ended excluded')
            : (ro ? 'inclusiv inactivi' : 'inactive included');
        $('campMatchPreview').innerHTML = `
            <strong>${res.count} ${ro ? 'salariați eligibili' : 'employees match'}</strong>
            <div class="small">${esc(trkName)} · ${esc(incOv)} · ${esc(excIn)}</div>`;
    }

    function openCampaignModal(days = 62) {
        app.campNameManual = false;
        $('campIncludeOverdue').checked = false;
        $('campExcludeInactive').checked = true;
        document.querySelectorAll('.quick-win-btn').forEach(b => b.classList.toggle('active', Number(b.dataset.days) === days));
        const now = new Date();
        const end = new Date();
        end.setDate(end.getDate() + days);
        const fIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;
        const tIso = `${end.getFullYear()}-${String(end.getMonth() + 1).padStart(2, '0')}-${String(end.getDate()).padStart(2, '0')}`;
        $('campFromInput').value = fIso;
        $('campToInput').value = tIso;
        syncCampaignDefaultName();
        $('campaignModal').classList.remove('hidden');
        setOverlayOpen(true, $('campNameInput'));
        updateCampaignMatchPreview();
    }

    function closeCampaignModal() {
        $('campaignModal').classList.add('hidden');
        setOverlayOpen(false);
    }

    function wireEvents() {
        document.querySelectorAll('#mainNav .nav-item').forEach(b => b.addEventListener('click', () => switchTab(b.dataset.tab)));
        $('railCollapseBtn')?.addEventListener('click', () => applyRailCollapsed(!app.railCollapsed));
        $('mobileNavBtn').addEventListener('click', () => { $('leftRail').classList.add('open'); $('navBackdrop').classList.remove('hidden'); });
        $('navBackdrop').addEventListener('click', () => { $('leftRail').classList.remove('open'); $('navBackdrop').classList.add('hidden'); });

        $('langSwitch').querySelectorAll('.seg-btn').forEach(b => b.addEventListener('click', () => applyLanguage(b.dataset.lang)));
        $('themeToggleBtn').addEventListener('click', () => applyTheme(app.theme === 'dark' ? 'light' : 'dark'));

        $('goTracksBtn').addEventListener('click', () => switchTab('tracks'));
        $('goCampaignsBtn').addEventListener('click', () => switchTab('campaigns'));
        document.querySelectorAll('[data-kpi-filter]').forEach(card => card.addEventListener('click', () => {
            const k = card.dataset.kpiFilter;
            app.empFilters = { search: '', department: '', service_unit: '', track: '', state: '', duration: '', contract_status: '' };
            if (k === 'active') {
                app.empFilters.contract_status = 'active';
            } else {
                app.empFilters.contract_status = 'active';
                app.empFilters.state = k;
            }
            populateFilterDropdowns();
            $('empSearchInput').value = '';
            switchTab('employees');
        }));
        $('topAddEmpBtn').addEventListener('click', () => openEmpDrawer(null));
        $('topNewCampaignBtn').addEventListener('click', () => openCampaignModal(62));
        $('campNewBtn').addEventListener('click', () => openCampaignModal(62));

        // Employee filters
        let searchDebounce = null;
        $('empSearchInput').addEventListener('input', ev => {
            app.empFilters.search = ev.target.value;
            clearTimeout(searchDebounce);
            searchDebounce = setTimeout(() => runSafe(() => loadEmployees()), 180);
        });
        [['empDeptFilter', 'department'], ['empUnitFilter', 'service_unit'], ['empTrackFilter', 'track'], ['empStateFilter', 'state'], ['empDurationFilter', 'duration'], ['empContractFilter', 'contract_status']].forEach(([id, key]) => {
            $(id).addEventListener('change', ev => { app.empFilters[key] = ev.target.value; runSafe(() => loadEmployees()); });
        });
        $('toggleShowCnp').addEventListener('change', ev => { app.showFullCnp = ev.target.checked; renderEmployeesTable(); });
        $('clearEmpFiltersBtn').addEventListener('click', () => {
            clearTimeout(searchDebounce);
            app.empFilters = { search: '', department: '', service_unit: '', track: '', state: '', duration: '', contract_status: '' };
            ['empSearchInput', 'empDeptFilter', 'empUnitFilter', 'empTrackFilter', 'empStateFilter', 'empDurationFilter', 'empContractFilter'].forEach(id => { $(id).value = ''; });
            runSafe(() => loadEmployees());
        });

        // Master & filtered exports
        $('exportFilteredXlsxBtn').addEventListener('click', () => {
            if (!app.employees.length) {
                showToast(app.lang === 'ro' ? 'Niciun salariat filtrat de exportat.' : 'No filtered employees to export.', 'err');
                return;
            }
            if (app.backendOnline) {
                const p = new URLSearchParams({ format: 'xlsx', lang: app.lang, filtered: '1' });
                Object.entries(app.empFilters).forEach(([k, v]) => { if (v) p.set(k, v); });
                window.location.href = `/api/employees/export?${p.toString()}`;
            } else {
                downloadBlob(
                    DEMO.exportMasterBytes(app.lang, app.employees),
                    'workforce_filtered.xlsx',
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                );
            }
        });
        $('exportMasterXlsxBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=xlsx&lang=${app.lang}`;
            else downloadBlob(DEMO.exportMasterBytes(app.lang), 'workforce_master.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        });
        $('exportMasterCsvBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=csv&lang=${app.lang}`;
            else {
                const allEmps = DEMO.listEmployees({});
                const baseCols = ['id', 'full_name', 'service_unit', 'department', 'job_title', 'national_id', 'email', 'phone', 'contract_status', 'notes'];
                const trks = app.dashboard?.tracks || [];
                const trCols = [];
                trks.forEach(t => trCols.push(`${t.slug}_exam_date`, `${t.slug}_duration_months`, `${t.slug}_valid_until`, `${t.slug}_conditional`));
                const allHdr = [...baseCols, ...trCols];
                const lines = [
                    allHdr.join(','),
                    ...allEmps.map(e => {
                        const base = baseCols.map(c => (c === 'id' ? safeCsvCell(e[c]) : safeCsvCell(e[c])));
                        const recs = e.records || {};
                        const extras = [];
                        trks.forEach(t => {
                            const r = recs[t.slug] || {};
                            extras.push(safeCsvCell(r.exam_date || ''), safeCsvCell(r.duration_months || ''), safeCsvCell(r.valid_until || ''), safeCsvCell(r.conditional ? '1' : '0'));
                        });
                        return [...base, ...extras].join(',');
                    })
                ];
                downloadBlob('\uFEFF' + lines.join('\n'), 'workforce_master.csv', 'text/csv;charset=utf-8');
            }
        });
        $('exportMasterJsonBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=json&lang=${app.lang}`;
            else downloadBlob(JSON.stringify({ tracks: app.dashboard.tracks, employees: DEMO.listEmployees({}) }, null, 2), 'workforce_master.json', 'application/json');
        });

        // Employee drawer
        $('empCnpInput').addEventListener('input', updateCnpHint);
        const autoFillDeptFromUnit = () => {
            if ($('empDeptInput').value.trim()) return;
            const unitVal = $('empUnitInput').value.trim().toLowerCase();
            if (!unitVal) return;
            const hit = (app.dashboard?.service_heatmap || []).find(u => (u.service_unit || '').trim().toLowerCase() === unitVal);
            if (hit && hit.department) $('empDeptInput').value = hit.department;
        };
        $('empUnitInput').addEventListener('change', autoFillDeptFromUnit);
        $('empContractSelect').addEventListener('change', () => {
            app.empContractManual = true;
            syncSuspensionPanel();
        });
        $('empNotesInput').addEventListener('input', handleNotesAutoDetect);
        $('closeEmpDrawerBtn').addEventListener('click', closeEmpDrawer);
        $('cancelEmpDrawerBtn').addEventListener('click', closeEmpDrawer);
        $('empDrawerBackdrop').addEventListener('click', closeEmpDrawer);
        $('empForm').addEventListener('submit', (ev) => {
            ev.preventDefault();
            runSafe(async () => {
                const records = {};
                document.querySelectorAll('#empTrackFields .track-edit-card').forEach(card => {
                    const slug = card.dataset.slug;
                    records[slug] = {
                        exam_date: card.querySelector('.tf-exam')?.value || null,
                        duration_months: card.querySelector('.tf-dur')?.value || null,
                        valid_until: card.querySelector('.tf-valid')?.value || null,
                        scheduled_date: card.querySelector('.tf-sched')?.value || null,
                        conditional: Boolean(card.querySelector('.tf-cond')?.checked)
                    };
                });
                const contractSt = $('empContractSelect').value;
                const payload = {
                    full_name: $('empNameInput').value.trim(),
                    national_id: $('empCnpInput').value.trim(),
                    service_unit: $('empUnitInput').value.trim(),
                    department: $('empDeptInput').value.trim(),
                    job_title: $('empRoleInput').value.trim(),
                    contract_status: contractSt,
                    contract_status_manual: app.empContractManual,
                    suspension_info: buildSuspensionInfo(
                        contractSt,
                        $('empSuspReason').value,
                        $('empSuspFrom').value,
                        $('empSuspUntil').value,
                        app.lang
                    ),
                    email: $('empEmailInput').value.trim(),
                    phone: $('empPhoneInput').value.trim(),
                    notes: $('empNotesInput').value.trim(),
                    records
                };
                const eid = $('empEditId').value;
                if (app.backendOnline) {
                    await apiJson(eid ? `/api/employees/${eid}` : '/api/employees', { method: eid ? 'PUT' : 'POST', body: JSON.stringify(payload) });
                } else {
                    DEMO.saveEmployee(eid || null, payload);
                }
                closeEmpDrawer();
                showToast(app.lang === 'ro' ? 'Salariat salvat.' : 'Employee saved.');
                await refreshWorkspace();
            });
        });
        $('deleteEmpBtn').addEventListener('click', () => runSafe(async () => {
            const eid = $('empEditId').value;
            if (!eid) return;
            const empName = $('empNameInput').value.trim() || `#${eid}`;
            const msg = app.lang === 'ro' ? `Ștergi salariatul "${empName}"?` : `Delete employee "${empName}"?`;
            if (!window.confirm(msg)) return;
            if (app.backendOnline) await apiJson(`/api/employees/${eid}`, { method: 'DELETE' });
            else DEMO.deleteEmployee(eid);
            closeEmpDrawer();
            showToast(app.lang === 'ro' ? 'Salariat șters.' : 'Employee deleted.');
            await refreshWorkspace();
        }));

        // Campaigns
        $('campaignSelect').addEventListener('change', ev => { app.activeCampaignId = Number(ev.target.value); runSafe(() => loadCampaignDetails()); });
        $('campDeleteBtn').addEventListener('click', () => runSafe(async () => {
            if (!app.activeCampaignId) return;
            const msg = app.lang === 'ro' ? 'Ștergi ciclul de programare selectat?' : 'Delete the selected scheduling cycle?';
            if (!window.confirm(msg)) return;
            if (app.backendOnline) await apiJson(`/api/campaigns/${app.activeCampaignId}`, { method: 'DELETE' });
            else DEMO.deleteCampaign(app.activeCampaignId);
            app.activeCampaignId = null;
            await refreshWorkspace();
        }));
        $('campBulkApplyBtn').addEventListener('click', () => runSafe(async () => {
            if (!app.activeCampaignId) return;
            const patch = {
                service_unit: $('campBulkUnit').value,
                scheduled_date: $('campBulkDate').value,
                fa_status: $('campBulkFa').value
            };
            if (app.backendOnline) await apiJson(`/api/campaigns/${app.activeCampaignId}/bulk-update`, { method: 'POST', body: JSON.stringify(patch) });
            else DEMO.bulkUpdateCampaign(app.activeCampaignId, patch);
            showToast(app.lang === 'ro' ? 'Actualizare în masă aplicată.' : 'Bulk update applied.');
            await loadCampaignDetails();
        }));
        $('campApplyFaBtn').addEventListener('click', () => runSafe(async () => {
            if (!app.activeCampaignId) return;
            const res = app.backendOnline
                ? await apiJson(`/api/campaigns/${app.activeCampaignId}/apply-fa`, { method: 'POST', body: '{}' })
                : DEMO.applyCampaignFa(app.activeCampaignId);
            showToast(app.lang === 'ro'
                ? `${res.applied_count} fișe FA aplicate în Master DB cu valabilitate recalculată!`
                : `Applied ${res.applied_count} completed FA checkup(s) to Master DB!`);
            await refreshWorkspace();
        }));

        const exportCamp = (kind) => {
            if (!app.activeCampaignId) return;
            if (app.backendOnline) {
                window.location.href = `/api/campaigns/${app.activeCampaignId}/export?kind=${kind}&lang=${app.lang}`;
            } else {
                const file = DEMO.exportCampaignBytes(app.activeCampaignId, kind, app.lang);
                if (file) downloadBlob(file.bytes, file.filename, file.mime);
            }
        };
        $('expTrackerBtn').addEventListener('click', () => exportCamp('tracker_xlsx'));
        $('expSignoffMultiBtn').addEventListener('click', () => exportCamp('signoff_multisheet'));
        $('expSplitZipBtn').addEventListener('click', () => exportCamp('split_zip'));
        $('expEmlZipBtn').addEventListener('click', () => exportCamp('eml_zip'));
        $('dispatchDlEmlBtn').addEventListener('click', () => exportCamp('eml_zip'));

        // Campaign Modal
        $('closeCampaignModalBtn').addEventListener('click', closeCampaignModal);
        $('cancelCampaignModalBtn').addEventListener('click', closeCampaignModal);
        $('campaignModal').addEventListener('click', ev => {
            if (ev.target === $('campaignModal')) closeCampaignModal();
        });
        document.addEventListener('keydown', ev => {
            if (ev.key !== 'Escape') return;
            if (!$('empDrawer').classList.contains('hidden')) closeEmpDrawer();
            else if (!$('campaignModal').classList.contains('hidden')) closeCampaignModal();
            else if ($('leftRail').classList.contains('open')) {
                $('leftRail').classList.remove('open');
                $('navBackdrop').classList.add('hidden');
                $('mobileNavBtn')?.focus();
            }
        });
        $('campNameInput').addEventListener('input', () => { app.campNameManual = true; });
        document.querySelectorAll('.quick-win-btn').forEach(btn => btn.addEventListener('click', () => {
            document.querySelectorAll('.quick-win-btn').forEach(b => b.classList.toggle('active', b === btn));
            const end = new Date(); end.setDate(end.getDate() + Number(btn.dataset.days));
            $('campToInput').value = `${end.getFullYear()}-${String(end.getMonth() + 1).padStart(2, '0')}-${String(end.getDate()).padStart(2, '0')}`;
            syncCampaignDefaultName();
            updateCampaignMatchPreview();
        }));
        ['campTrackSelect', 'campFromInput', 'campToInput', 'campIncludeOverdue', 'campExcludeInactive'].forEach(id => {
            $(id).addEventListener('change', () => {
                if (['campTrackSelect', 'campFromInput', 'campToInput'].includes(id)) syncCampaignDefaultName();
                updateCampaignMatchPreview();
            });
        });
        $('campaignForm').addEventListener('submit', (ev) => {
            ev.preventDefault();
            runSafe(async () => {
                const payload = {
                    name: $('campNameInput').value.trim(),
                    track_slug: $('campTrackSelect').value,
                    date_from: $('campFromInput').value,
                    date_to: $('campToInput').value,
                    include_overdue: $('campIncludeOverdue').checked,
                    exclude_inactive: $('campExcludeInactive').checked
                };
                const res = app.backendOnline
                    ? await apiJson('/api/campaigns', { method: 'POST', body: JSON.stringify(payload) })
                    : { campaign: DEMO.createCampaign(payload) };
                closeCampaignModal();
                app.activeCampaignId = res.campaign.id;
                showToast(app.lang === 'ro' ? 'Ciclu creat.' : 'Scheduling cycle created.');
                switchTab('campaigns');
                await refreshWorkspace();
            });
        });

        // Smart Import
        const dz = $('importDropzone');
        dz.addEventListener('click', () => $('importFileInput').click());
        dz.addEventListener('keydown', ev => {
            if (ev.key === 'Enter') {
                ev.preventDefault();
                $('importFileInput').click();
            } else if (ev.key === ' ') {
                ev.preventDefault();
            }
        });
        dz.addEventListener('keyup', ev => {
            if (ev.key === ' ') {
                ev.preventDefault();
                $('importFileInput').click();
            }
        });
        dz.addEventListener('dragover', ev => { ev.preventDefault(); dz.classList.add('dragover'); });
        dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
        dz.addEventListener('drop', ev => {
            ev.preventDefault(); dz.classList.remove('dragover');
            const f = ev.dataTransfer.files?.[0];
            if (f) runImportPreview({ file: f });
        });
        $('importFileInput').addEventListener('change', ev => {
            const f = ev.target.files?.[0];
            if (f) runImportPreview({ file: f });
            ev.target.value = '';
        });
        $('loadSampleMasterBtn').addEventListener('click', () => runImportPreview({ sampleKind: 'ro_master_xlsx' }));
        $('loadSampleCertsBtn').addEventListener('click', () => runImportPreview({ sampleKind: 'generic_certs_csv' }));
        $('dlSampleMasterBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = '/api/import/sample?kind=ro_master_xlsx';
            else downloadBlob(DEMO.buildSampleMasterBytes(), 'sample_master_workforce_17col.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        });
        $('importSheetSelect').addEventListener('change', ev => runImportPreview({ sheetName: ev.target.value }));
        $('importSavedPresetSelect').addEventListener('change', ev => {
            const pr = app.presets.find(x => String(x.id) === ev.target.value);
            if (!pr || !app.importPreview) return;
            const cfgCols = pr.config?.columns || [];
            app.importPreview.columns.forEach((col, i) => {
                if (cfgCols[i] && cfgCols[i].header === col.header) col.target_field = cfgCols[i].target_field;
            });
            renderImportPreview();
        });
        $('commitImportBtn').addEventListener('click', () => runSafe(async () => {
            if (!app.importPreview || !app.importPayload) return;
            const usedSlugs = new Set();
            app.importPreview.columns.forEach(c => {
                if (String(c.target_field || '').startsWith('track.')) {
                    const slug = c.target_field.split('.')[1];
                    if (slug) usedSlugs.add(slug);
                }
            });
            const candidateTracks = app.importPreview.all_tracks || app.importPreview.detected_tracks || [];
            const selectedTracks = usedSlugs.size
                ? candidateTracks.filter(t => usedSlugs.has(t.slug))
                : (app.importPreview.detected_tracks || []);
            const spec = { columns: app.importPreview.columns, tracks: selectedTracks };
            const mode = $('importModeSelect').value;
            let res;
            if (app.backendOnline) {
                res = await apiJson('/api/import/commit', {
                    method: 'POST',
                    body: JSON.stringify({
                        ...app.importPayload,
                        sheet_name: $('importSheetSelect').value || undefined,
                        mapping: spec,
                        mode,
                        save_preset_name: $('importPresetName').value.trim()
                    })
                });
            } else {
                res = DEMO.commitImport(app.importPreview.rows, app.importPreview.headers, spec, mode);
            }
            $('importPreviewSection').classList.add('hidden');
            const rStat = res.result || {};
            if (mode === 'merge') {
                const up = rStat.updated ?? 0;
                const ins = rStat.inserted ?? 0;
                const sk = rStat.skipped ?? 0;
                showToast(app.lang === 'ro'
                    ? `Merge reușit: ${up} actualizați, ${ins} adăugați${sk ? `, ${sk} omiși (CNP negăsit fără nume)` : ''}.`
                    : `Merged cleanly: ${up} updated, ${ins} inserted${sk ? `, ${sk} skipped` : ''}.`);
            } else {
                showToast(app.lang === 'ro'
                    ? `Import reușit! ${res.hygiene.imported_rows} înregistrări curățate și salvate.`
                    : `Imported & cleaned ${res.hygiene.imported_rows} record(s).`);
            }
            await refreshWorkspace();
            switchTab('employees');
        }));

        // Dispatch & Contacts
        $('pruneContactsBtn').addEventListener('click', () => runSafe(async () => {
            const res = app.backendOnline
                ? await apiJson('/api/contacts/prune-unused', { method: 'POST', body: '{}' })
                : { removed_count: DEMO.pruneUnusedContacts() };
            showToast(app.lang === 'ro'
                ? `${res.removed_count} servicii fără angajați au fost eliminate.`
                : `Removed ${res.removed_count} unused service contact(s).`);
            await refreshWorkspace();
        }));
        $('saveContactsBtn').addEventListener('click', () => runSafe(async () => {
            await persistContactsNow(app.lang === 'ro' ? 'Contacte salvate.' : 'Service directory saved.');
        }));
        $('globalEmailSubject').addEventListener('focus', () => { app.emailTemplateFocusId = 'globalEmailSubject'; });
        $('globalEmailBody').addEventListener('focus', () => { app.emailTemplateFocusId = 'globalEmailBody'; });
        $('saveGlobalEmailTplBtn').addEventListener('click', () => runSafe(async () => {
            const subject = $('globalEmailSubject').value;
            const body = $('globalEmailBody').value;
            if (app.backendOnline) {
                await apiJson('/api/email-templates/global', { method: 'PUT', body: JSON.stringify({ lang: app.lang, subject, body, reset: false }) });
            } else {
                DEMO.saveGlobalEmailTemplate(app.lang, subject, body, false);
            }
            showToast(app.lang === 'ro' ? 'Șablon email global salvat pentru toate compartimentele.' : 'Global email template saved for all service units.');
            await renderDispatchPreviews();
        }));
        $('resetGlobalEmailTplBtn').addEventListener('click', () => runSafe(async () => {
            if (app.backendOnline) {
                await apiJson('/api/email-templates/global', { method: 'PUT', body: JSON.stringify({ lang: app.lang, subject: '', body: '', reset: true }) });
            } else {
                DEMO.saveGlobalEmailTemplate(app.lang, '', '', true);
            }
            showToast(app.lang === 'ro' ? 'Șablon global resetat la varianta implicită.' : 'Global email template reset to default.');
            await renderDispatchPreviews();
        }));
        $('dispatchSendSmtpBtn').addEventListener('click', async () => {
            if (!app.activeCampaignId || !app.backendOnline) return;
            try {
                const res = await apiJson(`/api/campaigns/${app.activeCampaignId}/send-smtp`, { method: 'POST', body: JSON.stringify({ lang: app.lang }) });
                showToast(`Sent ${res.sent.length} email(s) via SMTP.`);
            } catch (err) {
                showToast(err.message, 'err');
            }
        });

        // Tracks & Reset
        $('addTrackForm').addEventListener('submit', (ev) => {
            ev.preventDefault();
            runSafe(async () => {
                const en = $('newTrackEn').value.trim();
                const ro = $('newTrackRo').value.trim() || en;
                const color = safeHexColor($('newTrackColor').value, '#059669');
                const has_conditional = $('newTrackCond').checked;
                const slug = en.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '');
                if (app.backendOnline) await apiJson('/api/tracks', { method: 'POST', body: JSON.stringify({ slug, label_en: en, label_ro: ro, color, has_conditional }) });
                else DEMO.addTrack({ label_en: en, label_ro: ro, color, has_conditional });
                $('addTrackForm').reset();
                await refreshWorkspace();
            });
        });
        $('undoLastBtn').addEventListener('click', () => handleUndo(null));
        $('resetDemoBtn').addEventListener('click', () => runSafe(async () => {
            const msg = app.lang === 'ro'
                ? 'Resetezi spațiul de lucru la setul demo de 64 de salariați?'
                : 'Reset workspace to the clean 64-employee synthetic demo dataset?';
            if (!window.confirm(msg)) return;
            if (app.backendOnline) await apiJson('/api/workspace/reset-demo', { method: 'POST', body: '{}' });
            else DEMO.resetDemo();
            showToast(app.lang === 'ro' ? 'Datele demo sintetice au fost resetate.' : 'Reset to clean 64-employee synthetic demo dataset.');
            await refreshWorkspace();
        }));
    }

    async function init() {
        try {
            const h = await apiJson('/api/health');
            app.backendOnline = h && h.status === 'ok';
            app.smtp = h.smtp || app.smtp;
        } catch {
            app.backendOnline = false;
        }
        $('runtimeBadge').innerHTML = app.backendOnline
            ? '<span class="status-dot dot-green"></span><span class="runtime-text">LOCAL ENGINE</span>'
            : '<span class="status-dot dot-blue"></span><span class="runtime-text">BROWSER DEMO</span>';
        $('hostedDemoNotice').classList.toggle('hidden', app.backendOnline);

        applyLanguage(app.lang);
        applyTheme(app.theme);
        applyRailCollapsed(app.railCollapsed);
        wireEvents();
        await refreshWorkspace();
    }

    init();
})();
