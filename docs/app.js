(function () {
    const $ = id => document.getElementById(id);
    const I18N = window.WctI18n;
    const DEMO = window.WctDemoEngine;

    const app = {
        backendOnline: false,
        smtp: { configured: false, host: '', from_email: 'compliance@example.com' },
        lang: localStorage.getItem('wct_lang') === 'ro' ? 'ro' : 'en',
        theme: localStorage.getItem('wct_theme') === 'dark' ? 'dark' : 'light',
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
        campNameManual: false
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

    let toastTimer = null;
    function showToast(msg, kind = 'ok') {
        const el = $('toastBanner');
        el.textContent = msg;
        el.className = `toast ${kind}`;
        clearTimeout(toastTimer);
        toastTimer = setTimeout(() => el.classList.add('hidden'), 4200);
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

    function applyLanguage(lang) {
        app.lang = lang === 'ro' ? 'ro' : 'en';
        localStorage.setItem('wct_lang', app.lang);
        $('langSwitch').querySelectorAll('.seg-btn').forEach(b => b.classList.toggle('active', b.dataset.lang === app.lang));
        I18N.applyDom(app.lang);
        $('viewTitle').textContent = t(TITLE_MAP[app.activeTab] || 'navOverview');
        $('viewSubtitle').textContent = t(SUB_MAP[app.activeTab] || 'subOverview');
        applyTheme(app.theme);
        if (app.dashboard) renderAll();
    }

    function switchTab(tabId) {
        app.activeTab = tabId;
        document.querySelectorAll('#mainNav .nav-item').forEach(b => b.classList.toggle('active', b.dataset.tab === tabId));
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('active', p.id === `tab-${tabId}`));
        $('viewTitle').textContent = t(TITLE_MAP[tabId] || 'navOverview');
        $('viewSubtitle').textContent = t(SUB_MAP[tabId] || 'subOverview');
        $('leftRail').classList.remove('open');
        $('navBackdrop').classList.add('hidden');
        if (tabId === 'employees') loadEmployees();
        if (tabId === 'campaigns' || tabId === 'dispatch') loadCampaignDetails();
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
        $('railAlertText').textContent = `${s.overdue_checks} / ${s.due_30_checks}`;

        // KPI strip
        $('kpiActive').textContent = s.active_employees;
        $('kpiInactiveMeta').textContent = app.lang === 'ro'
            ? `${s.suspended_employees} suspendați · ${s.ended_employees} încheiați`
            : `${s.suspended_employees} suspended · ${s.ended_employees} ended`;
        $('kpiOverdue').textContent = s.overdue_checks;
        $('kpiDue30').textContent = s.due_30_checks;
        $('kpiDue60Meta').innerHTML = app.lang === 'ro'
            ? `<strong style="color:var(--primary)">+${s.due_60_checks}</strong> expiră în 31–60 zile`
            : `<strong style="color:var(--primary)">+${s.due_60_checks}</strong> due in 31–60 days`;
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
    }

    function renderTrackHealth(tracks) {
        const host = $('trackHealthList');
        host.innerHTML = '';
        tracks.forEach(tr => {
            const c = tr.counts || {};
            const total = Math.max(1, (c.valid || 0) + (c.due_60 || 0) + (c.due_30 || 0) + (c.overdue || 0));
            const card = document.createElement('div');
            card.className = 'track-bar-card';
            card.innerHTML = `
                <div class="track-bar-top">
                    <span><span class="status-dot" style="background:${esc(tr.color)};margin-right:6px;"></span>${esc(trackName(tr))}</span>
                    <span class="muted small">${c.enrolled || 0} ${app.lang === 'ro' ? 'înrolați' : 'enrolled'}${c.conditional ? ` · ${c.conditional} Cond.` : ''}</span>
                </div>
                <div class="stacked-bar">
                    <span class="seg-valid" style="width:${((c.valid || 0) / total) * 100}%"></span>
                    <span class="seg-due60" style="width:${((c.due_60 || 0) / total) * 100}%"></span>
                    <span class="seg-due30" style="width:${((c.due_30 || 0) / total) * 100}%"></span>
                    <span class="seg-overdue" style="width:${((c.overdue || 0) / total) * 100}%"></span>
                </div>
                <div class="track-legend">
                    <span><strong style="color:var(--danger)">${c.overdue || 0}</strong> ${stateLabel('overdue')}</span>
                    <span><strong style="color:var(--warn)">${c.due_30 || 0}</strong> ${stateLabel('due_30')}</span>
                    <span><strong style="color:var(--primary)">${c.due_60 || 0}</strong> ${stateLabel('due_60')}</span>
                    <span><strong style="color:var(--success)">${c.valid || 0}</strong> ${stateLabel('valid')}</span>
                </div>`;
            host.appendChild(card);
        });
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
            row.className = 'urgent-row';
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
            host.appendChild(row);
        });
    }

    function renderHeatmap(rows) {
        const tbody = $('heatmapTableBody');
        tbody.innerHTML = '';
        (rows || []).forEach(r => {
            const tr = document.createElement('tr');
            tr.className = 'clickable-row';
            tr.innerHTML = `
                <td class="strong">${esc(r.service_unit)}</td>
                <td class="muted">${esc(r.department || '—')}</td>
                <td>${r.headcount}</td>
                <td><span class="badge ${r.overdue ? 'badge-overdue' : 'badge-pending'}">${r.overdue}</span></td>
                <td><span class="badge ${r.due_30 ? 'badge-due_30' : 'badge-pending'}">${r.due_30}</span></td>
                <td><span class="badge ${r.due_60 ? 'badge-due_60' : 'badge-pending'}">${r.due_60}</span></td>
                <td>${r.short_cycle}</td>
                <td><span class="badge badge-valid">${r.valid}</span></td>`;
            tr.addEventListener('click', () => {
                app.empFilters.service_unit = r.service_unit;
                $('empUnitFilter').value = r.service_unit;
                switchTab('employees');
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

        // Bulk service filter + campaign track select
        fill($('campBulkUnit'), ro ? 'Toate Compartimentele' : 'All Service Units', d.filters.service_units, '');
        $('campBulkFa').innerHTML = `<option value="">${ro ? 'Păstrează Status FA' : 'Keep FA Status'}</option>` + FA_KEYS.map(k => `<option value="${k}">${esc(faLabel(k))}</option>`).join('');
        $('campTrackSelect').innerHTML = d.tracks.map(t => `<option value="${esc(t.slug)}">${esc(trackName(t))}</option>`).join('');
    }

    async function loadEmployees() {
        const f = app.empFilters;
        if (app.backendOnline) {
            const p = new URLSearchParams();
            Object.entries(f).forEach(([k, v]) => { if (v) p.set(k, v); });
            const res = await apiJson(`/api/employees?${p.toString()}`);
            app.employees = res.employees || [];
        } else {
            app.employees = DEMO.listEmployees(f);
        }
        renderEmployeesTable();
    }

    function renderEmployeesTable() {
        const tracks = app.dashboard?.tracks || [];
        const ro = app.lang === 'ro';
        const thead = $('employeesTableHead');
        thead.innerHTML = `<tr>
            <th>#</th>
            <th>${ro ? 'Nume' : 'Employee'}</th>
            <th>${ro ? 'Compartiment / Direcție' : 'Service / Division'}</th>
            <th>${ro ? 'CNP (Vârstă / Sex)' : 'National ID'}</th>
            ${tracks.map(t => `<th>${esc(trackName(t))}</th>`).join('')}
            <th>${ro ? 'Contract' : 'Contract'}</th>
            <th>${ro ? 'Acțiuni' : 'Actions'}</th>
        </tr>`;

        const tbody = $('employeesTableBody');
        tbody.innerHTML = '';
        if (!app.employees.length) {
            tbody.innerHTML = `<tr><td colspan="${6 + tracks.length}" class="muted">${ro ? 'Niciun salariat nu corespunde filtrelor.' : 'No employees match current filters.'}</td></tr>`;
            return;
        }

        app.employees.forEach((emp, idx) => {
            const tr = document.createElement('tr');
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
        $('empEmailInput').value = emp?.email || '';
        $('empPhoneInput').value = emp?.phone || '';
        $('empNotesInput').value = emp?.notes || '';
        updateCnpHint();

        const container = $('empTrackFields');
        container.innerHTML = '';
        (app.dashboard?.tracks || []).forEach(tr => {
            const rec = emp?.records?.[tr.slug] || {};
            const card = document.createElement('div');
            card.className = 'track-edit-card';
            card.dataset.slug = tr.slug;
            card.innerHTML = `
                <div class="strong">${esc(trackName(tr))}</div>
                <div class="form-row-2">
                    <div class="field"><label>${app.lang === 'ro' ? 'Ultima Fișă' : 'Exam Date'}</label><input type="date" class="input input-sm tf-exam" value="${esc(rec.exam_date || '')}"></div>
                    <div class="field"><label>${app.lang === 'ro' ? 'Durată (luni)' : 'Duration (mo)'}</label><input type="number" min="1" max="120" class="input input-sm tf-dur" value="${esc(rec.duration_months || (tr.slug === 'occupational_health' ? 12 : ''))}"></div>
                    <div class="field"><label>${app.lang === 'ro' ? 'Valid până la' : 'Valid Until'}</label><input type="date" class="input input-sm tf-valid" value="${esc(rec.valid_until || '')}"></div>
                    <div class="field"><label>${app.lang === 'ro' ? 'Programare' : 'Scheduled Date'}</label><input type="date" class="input input-sm tf-sched" value="${esc(rec.scheduled_date || '')}"></div>
                </div>
                ${tr.has_conditional ? `<label class="checkbox-label"><input type="checkbox" class="tf-cond" ${rec.conditional ? 'checked' : ''}><span>${app.lang === 'ro' ? 'Apt condiționat (Cond. = Da)' : 'Conditional clearance'}</span></label>` : ''}`;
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
    }

    function closeEmpDrawer() {
        $('empDrawerBackdrop').classList.add('hidden');
        $('empDrawer').classList.add('hidden');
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
                <td><input type="date" class="input input-sm item-sched" value="${esc(it.scheduled_date || '')}"></td>
                <td>
                    <select class="input input-sm item-fa ${selCls}">${faOpts}</select>
                    ${it.applied_to_master ? `<span class="small muted">✓ Master</span>` : ''}
                </td>
                <td><input type="text" class="input input-sm item-note" value="${esc(it.fa_note || '')}" placeholder="..."></td>`;

            const updateItem = async (patch) => {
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
            };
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
        p.detected_tracks.forEach(tr => {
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
                <td><select class="input input-sm col-map-sel">${optsHtml}</select></td>`;
            tr.querySelector('.col-map-sel').addEventListener('change', ev => {
                col.target_field = ev.target.value;
            });
            tbody.appendChild(tr);
        });
    }

    function renderContacts(contacts) {
        const banner = $('smtpStatusBanner');
        if (!app.backendOnline) {
            banner.textContent = app.lang === 'ro'
                ? 'Static Browser Demo: poți edita contactele și descărca draft-uri Outlook (.eml .zip). Trimiterea automată SMTP necesită rularea serverului local cu .env configurat.'
                : 'Static Browser Demo: edit unit emails and download Outlook .eml drafts offline. Live SMTP requires running python app.py with .env configured.';
        } else if (app.smtp.configured) {
            banner.textContent = `✓ SMTP Ready (${app.smtp.host} · ${app.smtp.from_email})`;
        } else {
            banner.textContent = app.lang === 'ro'
                ? 'SMTP neconfigurat în .env — folosește butonul "Draft-uri Outlook (.eml .zip)" pentru deschidere instant în Outlook cu atașamentele Excel deja incluse.'
                : 'SMTP not configured in .env — download ready-to-send Outlook .eml drafts (.zip) with per-service Excel sheets pre-attached.';
        }
        $('dispatchSendSmtpBtn').disabled = !app.backendOnline || !app.smtp.configured || !app.activeCampaignId;

        const tbody = $('contactsTableBody');
        tbody.innerHTML = '';
        (contacts || []).forEach(c => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td class="strong">${esc(c.service_unit)}</td>
                <td><input type="text" class="input input-sm ct-name" value="${esc(c.manager_name || '')}"></td>
                <td><input type="email" class="input input-sm ct-email" value="${esc(c.manager_email || '')}"></td>
                <td><button type="button" class="btn btn-danger-outline btn-xs del-ct-btn" title="${app.lang === 'ro' ? 'Șterge serviciul' : 'Remove unit'}">✕</button></td>`;
            tr.dataset.unit = c.service_unit;
            tr.querySelector('.del-ct-btn').addEventListener('click', async () => {
                if (app.backendOnline) await apiJson(`/api/contacts/${encodeURIComponent(c.service_unit)}`, { method: 'DELETE' });
                else DEMO.deleteContact(c.service_unit);
                showToast(app.lang === 'ro' ? `Serviciul "${c.service_unit}" a fost șters.` : `Removed "${c.service_unit}".`);
                await refreshWorkspace();
            });
            tbody.appendChild(tr);
        });
    }

    async function renderDispatchPreviews() {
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
        previews.forEach(p => {
            const card = document.createElement('div');
            card.className = 'dispatch-card';
            card.innerHTML = `
                <div class="toolbar-row">
                    <strong>${esc(p.service_unit)}</strong>
                    <span class="badge badge-due_60">${p.count} · ${esc(p.attachment)}</span>
                </div>
                <div class="small muted">To: ${esc(p.manager_email || '—')}</div>
                <div class="small strong">${esc(p.subject)}</div>
                <pre class="dispatch-body-preview">${esc(p.body)}</pre>`;
            grid.appendChild(card);
        });
    }

    function renderTracksManage(tracks) {
        const host = $('tracksManageList');
        host.innerHTML = '';
        tracks.forEach(tr => {
            const row = document.createElement('div');
            row.className = 'urgent-row';
            row.innerHTML = `
                <div>
                    <div class="strong"><span class="status-dot" style="background:${esc(tr.color)};margin-right:6px;"></span>${esc(tr.label_en)} / ${esc(tr.label_ro)}</div>
                    <div class="small muted mono">${esc(tr.slug)}${tr.has_conditional ? ' · Conditional supported' : ''}</div>
                </div>
                <button type="button" class="btn btn-danger-outline btn-xs del-trk-btn">${t('btnDelete')}</button>`;
            row.querySelector('.del-trk-btn').addEventListener('click', async () => {
                if (app.backendOnline) await apiJson(`/api/tracks/${encodeURIComponent(tr.slug)}`, { method: 'DELETE' });
                else DEMO.deleteTrack(tr.slug);
                await refreshWorkspace();
            });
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
        $('campMatchPreview').textContent = app.lang === 'ro'
            ? `${res.count} salariați eligibili pentru acest ciclu`
            : `${res.count} matching employee(s) for this cycle`;
    }

    function openCampaignModal(days = 62) {
        app.campNameManual = false;
        const now = new Date();
        const end = new Date();
        end.setDate(end.getDate() + days);
        const fIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;
        const tIso = `${end.getFullYear()}-${String(end.getMonth() + 1).padStart(2, '0')}-${String(end.getDate()).padStart(2, '0')}`;
        $('campFromInput').value = fIso;
        $('campToInput').value = tIso;
        syncCampaignDefaultName();
        $('campaignModal').classList.remove('hidden');
        updateCampaignMatchPreview();
    }

    function wireEvents() {
        document.querySelectorAll('#mainNav .nav-item').forEach(b => b.addEventListener('click', () => switchTab(b.dataset.tab)));
        $('mobileNavBtn').addEventListener('click', () => { $('leftRail').classList.add('open'); $('navBackdrop').classList.remove('hidden'); });
        $('navBackdrop').addEventListener('click', () => { $('leftRail').classList.remove('open'); $('navBackdrop').classList.add('hidden'); });

        $('langSwitch').querySelectorAll('.seg-btn').forEach(b => b.addEventListener('click', () => applyLanguage(b.dataset.lang)));
        $('themeToggleBtn').addEventListener('click', () => applyTheme(app.theme === 'dark' ? 'light' : 'dark'));

        $('goTracksBtn').addEventListener('click', () => switchTab('tracks'));
        $('goCampaignsBtn').addEventListener('click', () => switchTab('campaigns'));
        $('topAddEmpBtn').addEventListener('click', () => openEmpDrawer(null));
        $('topNewCampaignBtn').addEventListener('click', () => openCampaignModal(62));
        $('campNewBtn').addEventListener('click', () => openCampaignModal(62));

        // Employee filters
        $('empSearchInput').addEventListener('input', ev => { app.empFilters.search = ev.target.value; loadEmployees(); });
        [['empDeptFilter', 'department'], ['empUnitFilter', 'service_unit'], ['empTrackFilter', 'track'], ['empStateFilter', 'state'], ['empDurationFilter', 'duration'], ['empContractFilter', 'contract_status']].forEach(([id, key]) => {
            $(id).addEventListener('change', ev => { app.empFilters[key] = ev.target.value; loadEmployees(); });
        });
        $('toggleShowCnp').addEventListener('change', ev => { app.showFullCnp = ev.target.checked; renderEmployeesTable(); });
        $('clearEmpFiltersBtn').addEventListener('click', () => {
            app.empFilters = { search: '', department: '', service_unit: '', track: '', state: '', duration: '', contract_status: '' };
            ['empSearchInput', 'empDeptFilter', 'empUnitFilter', 'empTrackFilter', 'empStateFilter', 'empDurationFilter', 'empContractFilter'].forEach(id => { $(id).value = ''; });
            loadEmployees();
        });

        // Master exports
        $('exportMasterXlsxBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=xlsx&lang=${app.lang}`;
            else downloadBlob(DEMO.exportMasterBytes(app.lang), 'workforce_master.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        });
        $('exportMasterCsvBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=csv&lang=${app.lang}`;
            else {
                const cols = ['id', 'full_name', 'service_unit', 'department', 'job_title', 'national_id', 'email', 'phone', 'contract_status', 'notes'];
                const lines = [cols.join(','), ...app.employees.map(e => cols.map(c => `"${String(e[c] ?? '').replace(/"/g, '""')}"`).join(','))];
                downloadBlob(lines.join('\n'), 'workforce_master.csv', 'text/csv;charset=utf-8');
            }
        });
        $('exportMasterJsonBtn').addEventListener('click', () => {
            if (app.backendOnline) window.location.href = `/api/employees/export?format=json&lang=${app.lang}`;
            else downloadBlob(JSON.stringify({ tracks: app.dashboard.tracks, employees: app.employees }, null, 2), 'workforce_master.json', 'application/json');
        });

        // Employee drawer
        $('empCnpInput').addEventListener('input', updateCnpHint);
        $('closeEmpDrawerBtn').addEventListener('click', closeEmpDrawer);
        $('cancelEmpDrawerBtn').addEventListener('click', closeEmpDrawer);
        $('empDrawerBackdrop').addEventListener('click', closeEmpDrawer);
        $('empForm').addEventListener('submit', async (ev) => {
            ev.preventDefault();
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
            const payload = {
                full_name: $('empNameInput').value.trim(),
                national_id: $('empCnpInput').value.trim(),
                service_unit: $('empUnitInput').value.trim(),
                department: $('empDeptInput').value.trim(),
                job_title: $('empRoleInput').value.trim(),
                contract_status: $('empContractSelect').value,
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
        $('deleteEmpBtn').addEventListener('click', async () => {
            const eid = $('empEditId').value;
            if (!eid) return;
            if (app.backendOnline) await apiJson(`/api/employees/${eid}`, { method: 'DELETE' });
            else DEMO.deleteEmployee(eid);
            closeEmpDrawer();
            showToast(app.lang === 'ro' ? 'Salariat șters.' : 'Employee deleted.');
            await refreshWorkspace();
        });

        // Campaigns
        $('campaignSelect').addEventListener('change', ev => { app.activeCampaignId = Number(ev.target.value); loadCampaignDetails(); });
        $('campDeleteBtn').addEventListener('click', async () => {
            if (!app.activeCampaignId) return;
            if (app.backendOnline) await apiJson(`/api/campaigns/${app.activeCampaignId}`, { method: 'DELETE' });
            else DEMO.deleteCampaign(app.activeCampaignId);
            app.activeCampaignId = null;
            await refreshWorkspace();
        });
        $('campBulkApplyBtn').addEventListener('click', async () => {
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
        });
        $('campApplyFaBtn').addEventListener('click', async () => {
            if (!app.activeCampaignId) return;
            const res = app.backendOnline
                ? await apiJson(`/api/campaigns/${app.activeCampaignId}/apply-fa`, { method: 'POST', body: '{}' })
                : DEMO.applyCampaignFa(app.activeCampaignId);
            showToast(app.lang === 'ro'
                ? `${res.applied_count} fișe FA aplicate în Master DB cu valabilitate recalculată!`
                : `Applied ${res.applied_count} completed FA checkup(s) to Master DB!`);
            await refreshWorkspace();
        });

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
        $('closeCampaignModalBtn').addEventListener('click', () => $('campaignModal').classList.add('hidden'));
        $('cancelCampaignModalBtn').addEventListener('click', () => $('campaignModal').classList.add('hidden'));
        $('campNameInput').addEventListener('input', () => { app.campNameManual = true; });
        document.querySelectorAll('.quick-win-btn').forEach(btn => btn.addEventListener('click', () => {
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
        $('campaignForm').addEventListener('submit', async (ev) => {
            ev.preventDefault();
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
            $('campaignModal').classList.add('hidden');
            app.activeCampaignId = res.campaign.id;
            showToast(app.lang === 'ro' ? 'Ciclu creat.' : 'Scheduling cycle created.');
            switchTab('campaigns');
            await refreshWorkspace();
        });

        // Smart Import
        const dz = $('importDropzone');
        dz.addEventListener('click', () => $('importFileInput').click());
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
        $('commitImportBtn').addEventListener('click', async () => {
            if (!app.importPreview || !app.importPayload) return;
            const spec = { columns: app.importPreview.columns, tracks: app.importPreview.detected_tracks };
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
            showToast(app.lang === 'ro'
                ? `Import reușit! ${res.hygiene.imported_rows} înregistrări curățate și salvate.`
                : `Imported & cleaned ${res.hygiene.imported_rows} record(s).`);
            await refreshWorkspace();
            switchTab('employees');
        });

        // Dispatch & Contacts
        $('pruneContactsBtn').addEventListener('click', async () => {
            const res = app.backendOnline
                ? await apiJson('/api/contacts/prune-unused', { method: 'POST', body: '{}' })
                : { removed_count: DEMO.pruneUnusedContacts() };
            showToast(app.lang === 'ro'
                ? `${res.removed_count} servicii fără angajați au fost eliminate.`
                : `Removed ${res.removed_count} unused service contact(s).`);
            await refreshWorkspace();
        });
        $('saveContactsBtn').addEventListener('click', async () => {
            const list = [...document.querySelectorAll('#contactsTableBody tr')].map(tr => ({
                service_unit: tr.dataset.unit,
                manager_name: tr.querySelector('.ct-name').value.trim(),
                manager_email: tr.querySelector('.ct-email').value.trim()
            }));
            if (app.backendOnline) await apiJson('/api/contacts', { method: 'PUT', body: JSON.stringify({ contacts: list }) });
            else DEMO.saveContacts(list);
            showToast(app.lang === 'ro' ? 'Contacte salvate.' : 'Service directory saved.');
            await renderDispatchPreviews();
        });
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
        $('addTrackForm').addEventListener('submit', async (ev) => {
            ev.preventDefault();
            const en = $('newTrackEn').value.trim();
            const ro = $('newTrackRo').value.trim() || en;
            const color = $('newTrackColor').value;
            const has_conditional = $('newTrackCond').checked;
            const slug = en.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '');
            if (app.backendOnline) await apiJson('/api/tracks', { method: 'POST', body: JSON.stringify({ slug, label_en: en, label_ro: ro, color, has_conditional }) });
            else DEMO.addTrack({ label_en: en, label_ro: ro, color, has_conditional });
            $('addTrackForm').reset();
            await refreshWorkspace();
        });
        $('undoLastBtn').addEventListener('click', () => handleUndo(null));
        $('resetDemoBtn').addEventListener('click', async () => {
            if (app.backendOnline) await apiJson('/api/workspace/reset-demo', { method: 'POST', body: '{}' });
            else DEMO.resetDemo();
            showToast(app.lang === 'ro' ? 'Datele demo sintetice au fost resetate.' : 'Reset to clean 64-employee synthetic demo dataset.');
            await refreshWorkspace();
        });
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
            ? '<span class="status-dot dot-green"></span><span>LOCAL ENGINE</span>'
            : '<span class="status-dot dot-blue"></span><span>BROWSER DEMO</span>';
        $('hostedDemoNotice').classList.toggle('hidden', app.backendOnline);

        applyLanguage(app.lang);
        applyTheme(app.theme);
        wireEvents();
        await refreshWorkspace();
    }

    init();
})();
