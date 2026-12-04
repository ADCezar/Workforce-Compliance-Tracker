/* Client-side fallback & GitHub Pages Static Demo engine:
   - Full mirror of date/CNP parsing, synthetic 64-employee workforce, schema auto-mapper & data hygiene
   - Client-side .xlsx / .zip / .eml export via XlsxLite (zero server upload) */

(function () {
    const STORAGE_KEY = 'wct_demo_workspace_v1';
    const CNP_WEIGHTS = [2, 7, 9, 1, 4, 6, 3, 5, 8, 2, 7, 9];
    const FA_LABELS = {
        pending: ['Pending', 'De programat'],
        to_notify: ['To Notify', 'De anunțat'],
        to_send: ['To Send', 'De trimis'],
        email_sent: ['Email Sent', 'Trimis email'],
        in_progress: ['In Progress', 'Fișă în derulare'],
        role_change: ['Role Change', 'Schimbare funcție'],
        reschedule: ['Reschedule', 'De reprogramat'],
        fa_ok: ['Completed (FA)', 'FA']
    };

    function cleanWs(v) { return v == null ? '' : String(v).replace(/\s+/g, ' ').trim(); }

    function sanitizeHexColor(raw, fallback = '#2563eb') {
        const s = cleanWs(raw);
        return /^#[0-9a-fA-F]{6}$/.test(s) ? s : fallback;
    }

    function stripDiacritics(t) {
        return cleanWs(t)
            .replace(/[șş]/g, 's').replace(/[ȘŞ]/g, 'S')
            .replace(/[țţ]/g, 't').replace(/[ȚŢ]/g, 'T')
            .replace(/[ăĂ]/g, 'a').replace(/[âÂ]/g, 'a').replace(/[îÎ]/g, 'i')
            .normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    }

    function todayIso() {
        const d = new Date();
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }

    function shiftIso(days) {
        const d = new Date();
        d.setDate(d.getDate() + days);
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }

    function parseDate(val) {
        if (val == null || typeof val === 'boolean') return null;
        if (typeof val === 'number' && val >= 20000 && val <= 80000) {
            const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(val) * 86400000);
            return dt.toISOString().slice(0, 10);
        }
        const s = cleanWs(val);
        if (!s || /^(none|nan|nat|null|n\/a|-)$/i.test(s)) return null;
        if (/^\d{5}(?:\.0+)?$/.test(s)) {
            const serial = Math.round(Number(s));
            if (serial >= 20000 && serial <= 80000) {
                return new Date(Date.UTC(1899, 11, 30) + serial * 86400000).toISOString().slice(0, 10);
            }
        }
        const head = s.split('T')[0].split(' ')[0];
        const validIso = (y, mo, d) => {
            if (y < 1900 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
            const dt = new Date(Date.UTC(y, mo - 1, d));
            if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
            return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        };
        let m = head.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
        if (m) return validIso(Number(m[1]), Number(m[2]), Number(m[3]));
        m = head.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
        if (m) return validIso(Number(m[3]), Number(m[2]), Number(m[1]));
        return null;
    }

    function addMonths(isoDate, months) {
        const p = parseDate(isoDate);
        if (!p || !months || months <= 0) return null;
        const [y, m, d] = p.split('-').map(Number);
        const total = (m - 1) + Number(months);
        const ty = y + Math.floor(total / 12);
        const tm = (total % 12) + 1;
        const maxDay = new Date(ty, tm, 0).getDate();
        return `${ty}-${String(tm).padStart(2, '0')}-${String(Math.min(d, maxDay)).padStart(2, '0')}`;
    }

    function daysUntil(isoDate) {
        const p = parseDate(isoDate);
        if (!p) return null;
        const [y, m, d] = p.split('-').map(Number);
        const target = new Date(y, m - 1, d);
        const now = new Date();
        const ref = new Date(now.getFullYear(), now.getMonth(), now.getDate());
        return Math.round((target - ref) / 86400000);
    }

    function complianceState(validUntil) {
        const delta = daysUntil(validUntil);
        if (delta == null) return 'missing';
        if (delta < 0) return 'overdue';
        if (delta <= 30) return 'due_30';
        if (delta <= 60) return 'due_60';
        return 'valid';
    }

    function parseCnp(raw) {
        const txt = String(raw ?? '').trim().replace(/\.0+$/, '');
        const digits = txt.replace(/\D/g, '');
        if (!digits) return { digits: '', masked: '', valid_checksum: false, sex: null, birth_date: null, age: null };
        if (digits.length !== 13) return { digits, masked: digits.length > 4 ? `${digits.slice(0, 4)}•••••` : digits, valid_checksum: false, sex: null, birth_date: null, age: null };
        let sum = 0;
        for (let i = 0; i < 12; i++) sum += Number(digits[i]) * CNP_WEIGHTS[i];
        const rem = sum % 11;
        const ctrl = rem === 10 ? 1 : rem;
        const valid = ctrl === Number(digits[12]);
        const s = digits[0];
        const cent = ({ '1': 1900, '2': 1900, '3': 1800, '4': 1800, '5': 2000, '6': 2000, '7': 1900, '8': 1900 })[s];
        const sex = ['1', '3', '5', '7'].includes(s) ? 'M' : (['2', '4', '6', '8'].includes(s) ? 'F' : null);
        let bd = null, age = null;
        if (cent) {
            const yy = cent + Number(digits.slice(1, 3));
            const mm = Number(digits.slice(3, 5));
            const dd = Number(digits.slice(5, 7));
            const dt = new Date(yy, mm - 1, dd);
            if (dt.getFullYear() === yy && dt.getMonth() === mm - 1 && dt.getDate() === dd) {
                bd = `${yy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
                const now = new Date();
                age = now.getFullYear() - yy - ((now.getMonth() + 1 < mm || (now.getMonth() + 1 === mm && now.getDate() < dd)) ? 1 : 0);
            }
        }
        return { digits, masked: `${digits.slice(0, 7)}••••••`, valid_checksum: valid, sex, birth_date: bd, age };
    }

    function genCnp(sex, year, month, day, county, seq) {
        const isM = String(sex).toUpperCase().startsWith('M');
        const s = year >= 2000 ? (isM ? '5' : '6') : (isM ? '1' : '2');
        const b12 = `${s}${String(year % 100).padStart(2, '0')}${String(month).padStart(2, '0')}${String(day).padStart(2, '0')}${String(county).padStart(2, '0')}${String(seq).padStart(3, '0')}`;
        let sum = 0;
        for (let i = 0; i < 12; i++) sum += Number(b12[i]) * CNP_WEIGHTS[i];
        const rem = sum % 11;
        return `${b12}${rem === 10 ? 1 : rem}`;
    }

    function parseContract(notes) {
        const raw = cleanWs(notes);
        if (!raw) return ['active', ''];
        const norm = stripDiacritics(raw).toLowerCase();
        const rangeM =
            norm.match(/(\d{1,2}[./-]\d{1,2}[./-]\d{4}\s*[-–]\s*\d{1,2}[./-]\d{1,2}[./-]\d{4})/) ||
            norm.match(/(\d{1,2}[./]\d{1,2}\s*[-–]\s*\d{1,2}[./]\d{1,2}[./]\d{4})/) ||
            norm.match(/(\d{1,2}[./-]\d{1,2}[./-]\d{4}\s+\d{1,2}[./-]\d{1,2}[./-]\d{4})/) ||
            norm.match(/(\d{1,2}[./-]\d{1,2}[./-]\d{4})/);
        let span = rangeM ? rangeM[1].trim().replace(/\s*[-–]\s*/, ' - ') : '';
        if (/^\d{1,2}[./-]\d{1,2}[./-]\d{4}\s+\d{1,2}[./-]\d{1,2}[./-]\d{4}$/.test(span)) span = span.replace(/\s+/, ' - ');
        const allDates = norm.match(/\d{1,2}[./-]\d{1,2}[./-]\d{4}/g) || [];
        const endDt = allDates.length ? allDates[allDates.length - 1] : '';

        if (/(decedat|deceased)/.test(norm)) return ['ended', endDt ? `Decedat: ${endDt}` : 'Decedat'];
        if (/(demisie|resigned)/.test(norm)) return ['ended', endDt ? `Demisie: ${endDt}` : 'Demisie'];
        if (/(pensionare|pensionat|retired)/.test(norm)) return ['ended', endDt ? `Pensionare: ${endDt}` : 'Pensionare'];
        if (/(acordul partilor|acord partilor)/.test(norm)) return ['ended', endDt ? `Acordul părților: ${endDt}` : 'Acordul părților'];
        if (/(concediere|concediat|dismissed)/.test(norm)) return ['ended', endDt ? `Concediere: ${endDt}` : 'Concediere'];
        if (/(expirare cim|expirare contract)/.test(norm)) return ['ended', endDt ? `Expirare CIM: ${endDt}` : 'Expirare CIM'];

        const resumeRe = /(?:incet(?:are|eaza)\s+(?:suspendare(?:\s+cim)?|ccc|cfp|cm|detasare)|revine in activitate)/;
        const normNoResume = norm.replace(new RegExp(resumeRe.source, 'g'), ' ');
        if (/(contract incheiat|cim incheiat|contract incetat|incetare cim|incetare contract|desfacere cim|incetare|incetat|lichidare|terminated|offboarded|plecat)/.test(normNoResume)) {
            return ['ended', endDt ? `Încetare CIM: ${endDt}` : 'Încetare CIM'];
        }
        const resM = norm.match(/(?:incet(?:are|eaza)\s+(?:suspendare(?:\s+cim)?|ccc|cfp|cm|detasare)|revine in activitate)(?:\D{0,24}(\d{1,2}[./-]\d{1,2}[./-]\d{4}))?/);
        if (resM) {
            const rdt = resM[1] || endDt;
            return ['active', rdt ? `Revenit: ${rdt}` : 'Revenit'];
        }
        if (/(crestere copil|ingrijire copil|parental|maternity)|\bccc\b/.test(norm)) {
            return ['suspended', span ? `CCC: ${span}` : 'CCC'];
        }
        if (/(fara plata|unpaid leave)|\bcfp\b/.test(norm)) {
            return ['suspended', span ? `CFP: ${span}` : 'CFP'];
        }
        if (/(concediu medical|medical leave)|\bcm\b/.test(norm)) {
            return ['suspended', span ? `CM: ${span}` : 'CM'];
        }
        if (/(inapt temporar|incapacitate temporara|temporarily unfit)/.test(norm)) {
            return ['suspended', span ? `Inapt temporar: ${span}` : 'Inapt temporar'];
        }
        if (/(suspendat|suspendare|suspended|concediu)/.test(norm)) {
            return ['suspended', span ? `Suspendat: ${span}` : 'Suspendat'];
        }
        if (/(detasare|detasat|secondment)/.test(norm)) {
            return ['active', span ? `Detașat: ${span}` : 'Detașat'];
        }
        return ['active', ''];
    }

    const UNIT_CATALOG = [
        ['Electrical Maintenance', 'Technical Directorate', ['Electrical Technician', 'High-Voltage Specialist', 'Automation Engineer'], true],
        ['Mechanical Systems', 'Technical Directorate', ['Mechanical Fitter', 'HVAC Technician', 'Diagnostics Engineer'], false],
        ['Field Operations', 'Operations Directorate', ['Field Coordinator', 'Ground Equipment Operator', 'Operations Technician'], true],
        ['Fleet Dispatch', 'Logistics & Fleet', ['Fleet Driver', 'Logistics Coordinator', 'Heavy Vehicle Operator'], true],
        ['Quality Assurance', 'Safety & Quality', ['HSE Inspector', 'Quality Auditor', 'Compliance Specialist'], false],
        ['IT Infrastructure', 'Corporate Services', ['Systems Administrator', 'Network Engineer', 'Helpdesk Analyst'], false],
        ['HR & Legal', 'Corporate Services', ['HR Specialist', 'Payroll Coordinator', 'Legal Advisor'], false]
    ];
    const M_FIRST = ['Andrei', 'Vlad', 'Mihai', 'Alexandru', 'Radu', 'Stefan', 'Cristian', 'Bogdan', 'Daniel', 'Matei', 'Tudor', 'Gabriel', 'Sorin', 'Florin', 'Robert', 'Darius'];
    const F_FIRST = ['Elena', 'Ioana', 'Maria', 'Ana', 'Alexandra', 'Cristina', 'Andreea', 'Diana', 'Raluca', 'Bianca', 'Laura', 'Simona', 'Monica', 'Teodora', 'Irina', 'Carmen'];
    const LAST = ['Popescu', 'Ionescu', 'Marinescu', 'Dumitrescu', 'Stoica', 'Stan', 'Gheorghe', 'Rusu', 'Matei', 'Dinu', 'Munteanu', 'Barbu', 'Tudor', 'Neagu', 'Preda', 'Voicu', 'Dragomir', 'Nistor', 'Sandu', 'Enache', 'Lupu', 'Comsa', 'Badea', 'Iliescu'];

    function createSeedState() {
        const deltas = [
            -42, -28, -19, -12, -7, -3,
            2, 5, 8, 11, 14, 17, 20, 22, 25, 27, 29,
            33, 36, 40, 43, 47, 50, 53, 56, 58, 59, 44, 52
        ];
        while (deltas.length < 64) deltas.push(72 + ((deltas.length - 29) * 8) % 240);

        const tracks = [
            { slug: 'occupational_health', label_en: 'Occupational Health', label_ro: 'Medicina Muncii', color: '#2563eb', has_conditional: true },
            { slug: 'traffic_safety', label_en: 'Traffic Safety', label_ro: 'Siguranța Circulației', color: '#7c3aed', has_conditional: false }
        ];
        const employees = [];
        const usedNames = new Set();

        for (let i = 0; i < 64; i++) {
            const [unit, dept, roles, hasTs] = UNIT_CATALOG[i % UNIT_CATALOG.length];
            const isM = i % 2 === 0;
            const fn = isM ? M_FIRST[Math.floor(i / 2) % M_FIRST.length] : F_FIRST[Math.floor(i / 2) % F_FIRST.length];
            const ln = LAST[(i * 5 + Math.floor(i / 7)) % LAST.length];
            let name = `${fn} ${ln}`;
            if (usedNames.has(name)) name = `${name}-${i + 1}`;
            usedNames.add(name);
            const cnp = genCnp(isM ? 'M' : 'F', 1968 + (i * 3) % 34, (i % 12) + 1, (i % 27) + 1, 41, 100 + i);
            let notes = '';
            if (i === 18) notes = 'CM: 05.11.2026 - 12.12.2026 (concediu medical)';
            else if (i === 33) notes = 'CCC: 01.09.2026 - 01.09.2027 (ingrijire copil)';
            else if (i === 49) notes = 'Suspendare CIM: 10.10.2026 - 10.01.2027';
            else if (i === 61) notes = 'Contract incheiat la 15.10.2026';
            const [cst, sinfo] = parseContract(notes);

            const delta = deltas[i];
            const dur = i % 9 === 0 ? 3 : (i % 4 === 0 ? 6 : 12);
            const exam = shiftIso(delta - Math.round(dur * 30.4));
            const valid = addMonths(exam, dur) || shiftIso(delta);
            const records = {
                occupational_health: {
                    track_slug: 'occupational_health',
                    exam_date: exam,
                    duration_months: dur,
                    valid_until: valid,
                    conditional: i % 8 === 1,
                    scheduled_date: (delta >= -15 && delta <= 25) ? shiftIso(4 + (i % 9)) : null
                }
            };
            if (hasTs || i % 5 === 0) {
                const td = i % 3 !== 0 ? delta + 22 : delta - 9;
                const tdur = i % 6 === 0 ? 6 : 12;
                const texam = shiftIso(td - Math.round(tdur * 30.4));
                records.traffic_safety = {
                    track_slug: 'traffic_safety',
                    exam_date: texam,
                    duration_months: tdur,
                    valid_until: addMonths(texam, tdur) || shiftIso(td),
                    conditional: false,
                    scheduled_date: td <= 14 ? shiftIso(7) : null
                };
            }
            employees.push({
                id: i + 1,
                full_name: name,
                national_id: cnp,
                service_unit: unit,
                department: dept,
                job_title: roles[Math.floor(i / UNIT_CATALOG.length) % roles.length],
                email: `${fn.toLowerCase()}.${ln.toLowerCase()}.${i + 1}@example.com`,
                phone: `+40 700 ${String(100 + i).padStart(3, '0')} ${String((i * 17) % 900 + 100)}`,
                notes,
                contract_status: cst,
                suspension_info: sinfo,
                records
            });
        }

        const winStart = todayIso().slice(0, 7) + '-01';
        const winEnd = shiftIso(62);
        const faCycle = ['fa_ok', 'email_sent', 'in_progress', 'to_notify', 'pending', 'reschedule'];
        const items = [];
        let ci = 0;
        for (const e of employees) {
            if (e.contract_status !== 'active') continue;
            const rec = e.records.occupational_health;
            if (rec.valid_until <= winEnd) {
                const st = faCycle[ci % faCycle.length];
                items.push({
                    id: ci + 1,
                    employee_id: e.id,
                    track_slug: 'occupational_health',
                    snapshot_exam_date: rec.exam_date,
                    snapshot_duration: rec.duration_months,
                    snapshot_valid_until: rec.valid_until,
                    scheduled_date: rec.scheduled_date || shiftIso(5 + (ci % 10)),
                    fa_status: st,
                    fa_note: st === 'fa_ok' ? 'Checked ok' : '',
                    applied_to_master: false
                });
                ci += 1;
            }
        }

        const contacts = UNIT_CATALOG.map(([unit]) => ({
            service_unit: unit,
            manager_name: `${unit.split(' ')[0]} Unit Lead`,
            manager_email: `${unit.toLowerCase().replace(/ /g, '.').replace(/&/g, 'and')}.lead@example.com`,
            extra_recipients: []
        }));

        return {
            tracks,
            employees,
            campaigns: [{
                id: 1,
                name: `Bi-Monthly Medical Cycle (${winStart.slice(0, 7)} -> ${winEnd.slice(0, 7)})`,
                track_slug: 'occupational_health',
                date_from: winStart,
                date_to: winEnd,
                include_overdue: true,
                exclude_inactive: true,
                status: 'active',
                items
            }],
            contacts,
            presets: [],
            emailTemplates: { global: {}, overrides: {} },
            audit: [{ id: 1, ts: Date.now() / 1000, action: 'SEED_DEMO', summary: 'Initialized 64 synthetic employees in Static Browser Demo.' }],
            nextEmpId: 65,
            nextCampId: 2,
            nextItemId: ci + 1
        };
    }

    let memState = null;
    function loadState() {
        if (memState) return memState;
        try {
            const raw = localStorage.getItem(STORAGE_KEY);
            if (raw) {
                memState = JSON.parse(raw);
                if (!Array.isArray(memState.undoStack)) memState.undoStack = [];
                if (!memState.emailTemplates) memState.emailTemplates = { global: {}, overrides: {} };
                if (!memState.emailTemplates.global) memState.emailTemplates.global = {};
                if (!memState.emailTemplates.overrides) memState.emailTemplates.overrides = {};
                return memState;
            }
        } catch { /* ignore */ }
        memState = createSeedState();
        memState.undoStack = [];
        saveState();
        return memState;
    }
    function saveState() {
        try { localStorage.setItem(STORAGE_KEY, JSON.stringify(memState)); } catch { /* ignore */ }
    }
    function recordDemoUndo(st, action, summary) {
        const auditId = Date.now() + Math.floor(Math.random() * 1000);
        const snap = JSON.parse(JSON.stringify({
            tracks: st.tracks,
            employees: st.employees,
            campaigns: st.campaigns,
            contacts: st.contacts,
            nextEmpId: st.nextEmpId,
            nextCampId: st.nextCampId,
            nextItemId: st.nextItemId
        }));
        if (!Array.isArray(st.undoStack)) st.undoStack = [];
        st.undoStack.unshift({ audit_id: auditId, summary, snap });
        if (st.undoStack.length > 10) st.undoStack.length = 10;
        st.audit.unshift({ id: auditId, ts: Date.now() / 1000, action, summary });
    }

    function enrichEmp(e) {
        const recs = {};
        for (const [k, r] of Object.entries(e.records || {})) {
            recs[k] = { ...r, state: complianceState(r.valid_until), days_left: daysUntil(r.valid_until) };
        }
        return { ...e, cnp_info: parseCnp(e.national_id), records: recs };
    }

    // Schema auto-mapper & CSV parser for Static Browser Demo
    function parseCsvMatrix(text) {
        const first = text.slice(0, 3000);
        const delim = ((first.match(/;/g) || []).length > (first.match(/,/g) || []).length) ? ';' : ((first.match(/\t/g) || []).length > (first.match(/,/g) || []).length ? '\t' : ',');
        const rows = [];
        let cur = '', row = [], inQ = false;
        for (let i = 0; i < text.length; i++) {
            const ch = text[i];
            if (inQ) {
                if (ch === '"' && text[i + 1] === '"') { cur += '"'; i++; }
                else if (ch === '"') inQ = false;
                else cur += ch;
            } else {
                if (ch === '"') inQ = true;
                else if (ch === delim) { row.push(cur); cur = ''; }
                else if (ch === '\n' || ch === '\r') {
                    if (ch === '\r' && text[i + 1] === '\n') i++;
                    row.push(cur); rows.push(row); row = []; cur = '';
                } else cur += ch;
            }
        }
        if (cur || row.length) { row.push(cur); rows.push(row); }
        return rows.filter(r => r.some(c => cleanWs(c)));
    }

    function detectSchemaClient(headers, rows) {
        const tracksMap = {};
        const usedId = new Set();
        let curTrack = null;
        const columns = headers.map((hdr, idx) => {
            const norm = stripDiacritics(hdr).toLowerCase();
            const samples = rows.slice(0, 20).map(r => r[idx]).filter(v => cleanWs(v));
            let target = 'ignore', slug = '', conf = 'unmapped';

            const idMap = [
                ['ignore', ['nr crt', 'nr.', 'nrcrt', 'no.', 'row #']],
                ['full_name', ['nume si prenume', 'nume prenume', 'full name', 'employee name', 'nume', 'salariat', 'angajat', 'employee']],
                ['service_unit', ['compartiment', 'serviciu', 'service unit', 'service', 'team', 'unit']],
                ['department', ['departament', 'department', 'directie', 'division', 'directorate']],
                ['job_title', ['functie', 'job title', 'role', 'position', 'post', 'job']],
                ['national_id', ['cnp', 'national id', 'ssn']],
                ['email', ['e-mail', 'email', 'mail']],
                ['phone', ['telefon', 'tel.', 'tel', 'phone', 'mobile']],
                ['notes', ['observatii', 'remarks', 'notes', 'note', 'comentarii']]
            ];
            if (/\b(aptitudine|medicina muncii|occupational|medical|health)\b/.test(norm)) {
                slug = 'occupational_health'; curTrack = slug;
                tracksMap[slug] = { slug, label_en: 'Occupational Health', label_ro: 'Medicina Muncii', color: '#2563eb', has_conditional: true };
                target = `track.${slug}.exam_date`; conf = 'high';
            } else if (/\b(siguranta|traffic|transport|fleet)\b/.test(norm)) {
                slug = 'traffic_safety'; curTrack = slug;
                tracksMap[slug] = { slug, label_en: 'Traffic Safety', label_ro: 'Siguranța Circulației', color: '#7c3aed', has_conditional: false };
                target = `track.${slug}.exam_date`; conf = 'high';
            } else {
                for (const [f, terms] of idMap) {
                    if (terms.some(t => norm === t || norm.includes(t)) && (f === 'ignore' || !usedId.has(f))) {
                        target = f; conf = 'high'; if (f !== 'ignore') usedId.add(f); break;
                    }
                }
                if (conf === 'unmapped') {
                    const tSlug = curTrack || 'compliance';
                    if (/\b(durata|duration|luni|months|period)\b/.test(norm)) {
                        slug = tSlug; target = `track.${slug}.duration_months`; conf = 'high';
                    } else if (/\b(valid|expir|due|valabil)\b/.test(norm)) {
                        slug = tSlug; target = `track.${slug}.valid_until`; conf = 'high';
                    } else if (/\b(cond|conditionat|conditional)\b/.test(norm)) {
                        slug = tSlug; target = `track.${slug}.conditional`; conf = 'high';
                    } else if (/\b(programare|scheduled|appointment)\b/.test(norm)) {
                        slug = tSlug; target = `track.${slug}.scheduled_date`; conf = 'high';
                    } else if (/\b(ssm|psi|iscir|cert|certificate|safety|security)\b/.test(norm)) {
                        slug = norm.replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'compliance';
                        curTrack = slug;
                        tracksMap[slug] = { slug, label_en: cleanWs(hdr), label_ro: cleanWs(hdr), color: '#059669', has_conditional: false };
                        target = `track.${slug}.exam_date`; conf = 'high';
                    } else if (samples.length) {
                        if (!usedId.has('email') && samples.filter(v => String(v).includes('@')).length >= samples.length / 2) {
                            target = 'email'; conf = 'sniffed'; usedId.add('email');
                        } else if (!usedId.has('national_id') && samples.filter(v => String(v).replace(/\D/g, '').length === 13).length >= samples.length / 2) {
                            target = 'national_id'; conf = 'sniffed'; usedId.add('national_id');
                        } else if (samples.filter(v => parseDate(v) != null).length >= samples.length / 2) {
                            slug = curTrack || 'compliance'; target = `track.${slug}.valid_until`; conf = 'sniffed';
                        }
                    }
                    if (slug && !tracksMap[slug]) {
                        tracksMap[slug] = { slug, label_en: slug === 'compliance' ? 'Compliance Check' : slug, label_ro: slug === 'compliance' ? 'Verificare Conformitate' : slug, color: '#059669', has_conditional: false };
                    }
                }
            }
            return { index: idx, header: hdr, samples: [...new Set(samples.map(cleanWs))].slice(0, 3), target_field: target, track_slug: slug, confidence: conf };
        });
        const detected_tracks = Object.keys(tracksMap).length ? Object.values(tracksMap) : [{ slug: 'compliance', label_en: 'Compliance Check', label_ro: 'Verificare Conformitate', color: '#059669', has_conditional: false }];
        const cleaned = applyMappingClient(headers, rows, { columns, tracks: detected_tracks });
        return { columns, detected_tracks, hygiene: cleaned.hygiene };
    }

    function applyMappingClient(headers, rows, spec) {
        const cols = spec.columns || [];
        const tracksMap = {};
        (spec.tracks || []).forEach(t => { tracksMap[t.slug] = { ...t }; });
        let wsFixes = 0, datesParsed = 0, validCnps = 0;
        const emps = [];
        for (const r of rows) {
            const emp = { full_name: '', national_id: '', service_unit: '', department: '', job_title: '', email: '', phone: '', notes: '', records: {} };
            for (const c of cols) {
                const raw = r[c.index];
                const t = c.target_field || 'ignore';
                if (t === 'ignore' || raw == null) continue;
                if (!t.startsWith('track.')) {
                    const str = String(raw);
                    const cl = cleanWs(str);
                    if (str && str !== cl) wsFixes += 1;
                    if (t === 'national_id') {
                        const cp = parseCnp(raw); emp.national_id = cp.digits || cl; if (cp.valid_checksum) validCnps += 1;
                    } else if (t in emp) emp[t] = cl;
                } else {
                    const [, slug, attr] = t.split('.');
                    if (!tracksMap[slug]) tracksMap[slug] = { slug, label_en: slug, label_ro: slug, color: '#059669', has_conditional: false };
                    const rec = emp.records[slug] || (emp.records[slug] = { track_slug: slug, exam_date: null, duration_months: null, valid_until: null, conditional: false, scheduled_date: null });
                    if (['exam_date', 'valid_until', 'scheduled_date'].includes(attr)) {
                        const d = parseDate(raw); if (d) { rec[attr] = d; datesParsed += 1; }
                    } else if (attr === 'duration_months') {
                        const n = parseInt(String(raw), 10); if (n >= 1 && n <= 120) rec.duration_months = n;
                    } else if (attr === 'conditional') {
                        rec.conditional = /^(da|yes|true|1|y)$/i.test(cleanWs(raw));
                    }
                }
            }
            if (!emp.full_name && !emp.national_id) continue;
            const [cst, si] = parseContract(emp.notes);
            emp.contract_status = cst; emp.suspension_info = si;
            for (const rec of Object.values(emp.records)) {
                if (!rec.valid_until && rec.exam_date && rec.duration_months) rec.valid_until = addMonths(rec.exam_date, rec.duration_months);
            }
            emps.push(emp);
        }
        return { tracks: Object.values(tracksMap), employees: emps, hygiene: { total_rows: rows.length, imported_rows: emps.length, whitespace_fixes: wsFixes, duplicate_units_merged: 0, dates_parsed: datesParsed, valid_cnps: validCnps, invalid_cnps: 0, inferred_suspended: 0, inferred_ended: 0 } };
    }

    function cleanFileName(s) { return cleanWs(s).replace(/[\\/?*\[\]:"<>|]/g, '').replace(/\s+/g, '_').replace(/^_|_$/g, '') || 'Service_Unit'; }
    function formatFa(st, note, lang) { const pair = FA_LABELS[st] || ['Pending', 'De programat']; const base = lang === 'ro' ? pair[1] : pair[0]; return note ? `${base} — ${note}` : base; }

    function makeSignoffRows(items, trackMeta, lang) {
        const tLbl = lang === 'ro' ? (trackMeta.slug === 'occupational_health' ? 'Aptitudine' : trackMeta.label_ro) : trackMeta.label_en;
        const hdr = lang === 'ro'
            ? ['Nr crt', 'Nume', 'Compartiment', tLbl, 'Durata', 'Valid', 'Programare', 'Semnătură salariat', 'Semnătură șef serviciu']
            : ['No.', 'Employee Name', 'Service / Unit', tLbl, 'Duration (mo)', 'Valid Until', 'Scheduled Date', 'Employee Signature', 'Unit Manager Signature'];
        const rows = [hdr];
        const styles = [[]];
        items.forEach((it, idx) => {
            rows.push([idx + 1, it.full_name, it.service_unit, it.snapshot_exam_date || '', it.snapshot_duration || '', it.snapshot_valid_until || '', it.scheduled_date || '', '', '']);
            const st = complianceState(it.snapshot_valid_until);
            styles.push({ 5: st === 'overdue' ? 3 : (st === 'due_30' ? 4 : 0) });
        });
        return {
            rows,
            styles,
            centerCols: [0, 3, 4, 5, 6],
            minWidths: { 0: 7, 1: 20, 2: 22, 3: 14, 4: 9, 5: 14, 6: 14, 7: 20, 8: 20 },
            maxWidths: { 0: 8, 1: 26, 2: 28, 3: 15, 4: 11, 5: 15, 6: 15, 7: 22, 8: 22 }
        };
    }

    const EMAIL_TEMPLATE_VARIABLES = [
        { token: '{{compartiment}}', alias: '{{service_unit}}', label_ro: 'Nume compartiment / serviciu', label_en: 'Service unit name' },
        { token: '{{sef_serviciu}}', alias: '{{manager_name}}', label_ro: 'Nume șef serviciu', label_en: 'Unit manager name' },
        { token: '{{email_serviciu}}', alias: '{{manager_email}}', label_ro: 'Email șef serviciu', label_en: 'Manager email' },
        { token: '{{tip_verificare}}', alias: '{{track}}', label_ro: 'Categorie verificare (ex. Medicina Muncii)', label_en: 'Compliance track' },
        { token: '{{perioada}}', alias: '{{period}}', label_ro: 'Perioada ciclului', label_en: 'Cycle window' },
        { token: '{{ciclu}}', alias: '{{cycle_name}}', label_ro: 'Denumire ciclu', label_en: 'Cycle name' },
        { token: '{{numar_salariati}}', alias: '{{count}}', label_ro: 'Număr salariați', label_en: 'Employee count' },
        { token: '{{lista_salariati}}', alias: '{{roster_summary}}', label_ro: 'Lista sumar salariați', label_en: 'Employee roster summary' },
        { token: '{{fisier_atasat}}', alias: '{{attachment}}', label_ro: 'Nume fișier Excel atașat', label_en: 'Attached Excel filename' }
    ];

    function defaultEmailTemplate(lang) {
        if (lang === 'ro') {
            return {
                subject: 'Programare {{tip_verificare}} — {{compartiment}} ({{perioada}})',
                body: [
                    'Bună ziua, {{sef_serviciu}},',
                    '',
                    'Vă transmitem atașat tabelul nominal ({{fisier_atasat}}) cu cei {{numar_salariati}} salariați din cadrul {{compartiment}} incluși în ciclul de programare pentru {{tip_verificare}} (perioada {{perioada}}).',
                    '',
                    'Vă rugăm să informați salariații din listă cu privire la programare și să ne returnați tabelul semnat de salariați și de șeful de compartiment după confirmare.',
                    '',
                    'Rezumat salariați ({{numar_salariati}}):',
                    '{{lista_salariati}}',
                    '',
                    'Pentru orice modificări sau reprogramări (concedii, ture, indisponibilități), vă rugăm să ne răspundeți la acest email.',
                    '',
                    'Vă mulțumim pentru colaborare!',
                    'Cu stimă,',
                    'Departamentul Resurse Umane / Conformitate'
                ].join('\n')
            };
        }
        return {
            subject: '{{track}} Scheduling — {{service_unit}} ({{period}})',
            body: [
                'Hello {{manager_name}},',
                '',
                'Please find attached the nominal roster ({{attachment}}) listing {{count}} employee(s) from {{service_unit}} scheduled for {{track}} during {{period}}.',
                '',
                'Kindly notify the team members below and return the signed attendance sheet (employee and unit manager signatures) once confirmed.',
                '',
                'Employee summary ({{count}}):',
                '{{roster_summary}}',
                '',
                'If any rescheduling is needed due to leave or shift constraints, please reply directly to this email.',
                '',
                'Best regards,',
                'HR Compliance Desk'
            ].join('\n')
        };
    }

    function formatDisplayDate(isoStr, lang) {
        const p = parseDate(isoStr);
        if (!p) return '-';
        if (lang === 'ro') {
            const [y, m, d] = p.split('-');
            return `${d}.${m}.${y}`;
        }
        return p;
    }

    function renderEmailTemplate(subjTpl, bodyTpl, ctx) {
        const lowered = {};
        Object.keys(ctx).forEach(k => { lowered[k.toLowerCase()] = ctx[k]; });
        const subFn = s => String(s || '').replace(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g, (m, k) => {
            const lk = String(k).trim().toLowerCase();
            return Object.prototype.hasOwnProperty.call(lowered, lk) ? lowered[lk] : m;
        });
        return { subject: subFn(subjTpl), body: subFn(bodyTpl) };
    }

    function normalizeExtraRecipients(raw) {
        if (!Array.isArray(raw)) return [];
        const out = [];
        const seen = new Set();
        raw.forEach(entry => {
            const name = typeof entry === 'object' && entry ? cleanWs(entry.name) : '';
            const rawEmail = typeof entry === 'object' && entry ? cleanWs(entry.email) : cleanWs(entry);
            if (!rawEmail) return;
            rawEmail.split(/[,;\n]+/).forEach(part => {
                const email = cleanWs(part);
                if (!email) return;
                const low = email.toLowerCase();
                if (seen.has(low)) return;
                seen.add(low);
                out.push({ name, email });
            });
        });
        return out;
    }

    function collectContactEmails(contact, fallbackServiceName = '') {
        const out = [];
        const seen = new Set();
        const add = raw => {
            const s = cleanWs(raw);
            if (!s) return;
            s.split(/[,;\n]+/).forEach(part => {
                const addr = cleanWs(part);
                if (!addr) return;
                const low = addr.toLowerCase();
                if (seen.has(low)) return;
                seen.add(low);
                out.push(addr);
            });
        };
        add(contact?.manager_email);
        (contact?.extra_recipients || []).forEach(r => add(typeof r === 'object' && r ? r.email : r));
        if (!out.length && fallbackServiceName) {
            out.push(`${cleanFileName(fallbackServiceName).toLowerCase()}@example.com`);
        }
        return out;
    }

    function buildServiceEmail(serviceName, camp, grp, trackMeta, contact, lang, globalTpl, overrideTpl) {
        const trackLbl = cleanWs(lang === 'ro' ? (trackMeta.label_ro || trackMeta.label_en) : (trackMeta.label_en || trackMeta.slug));
        const dFrom = formatDisplayDate(camp.date_from, lang);
        const dTo = formatDisplayDate(camp.date_to, lang);
        const period = (dFrom !== '-' && dTo !== '-') ? (lang === 'ro' ? `${dFrom} – ${dTo}` : `${dFrom} to ${dTo}`) : (dFrom !== '-' ? dFrom : (dTo !== '-' ? dTo : '-'));
        const attachment = `${cleanFileName(serviceName)}.xlsx`;
        const mgrName = cleanWs(contact?.manager_name) || (lang === 'ro' ? `echipa ${serviceName}` : `${serviceName} team`);
        const allEmails = collectContactEmails(contact, serviceName);
        const mgrEmail = allEmails.join(', ');
        const roster = grp.map((x, i) => {
            const validDisp = formatDisplayDate(x.snapshot_valid_until, lang);
            const schedP = parseDate(x.scheduled_date);
            const schedDisp = schedP ? formatDisplayDate(schedP, lang) : (lang === 'ro' ? 'de stabilit' : 'TBD');
            return lang === 'ro'
                ? `  ${i + 1}. ${x.full_name} | Valid: ${validDisp} | Programare: ${schedDisp}`
                : `  ${i + 1}. ${x.full_name} | Valid Until: ${validDisp} | Scheduled: ${schedDisp}`;
        }).join('\n');

        const ctx = {
            compartiment: serviceName,
            service_unit: serviceName,
            sef_serviciu: mgrName,
            manager_name: mgrName,
            email_serviciu: mgrEmail,
            manager_email: mgrEmail,
            tip_verificare: trackLbl,
            track: trackLbl,
            perioada: period,
            period: period,
            ciclu: cleanWs(camp.name) || period,
            cycle_name: cleanWs(camp.name) || period,
            numar_salariati: String(grp.length),
            count: String(grp.length),
            lista_salariati: roster,
            roster_summary: roster,
            fisier_atasat: attachment,
            attachment: attachment
        };
        const def = defaultEmailTemplate(lang);
        const subjTpl = (overrideTpl?.subject || '').trim() ? overrideTpl.subject : ((globalTpl?.subject || '').trim() ? globalTpl.subject : def.subject);
        const bodyTpl = (overrideTpl?.body || '').trim() ? overrideTpl.body : ((globalTpl?.body || '').trim() ? globalTpl.body : def.body);
        const rendered = renderEmailTemplate(subjTpl, bodyTpl, ctx);
        return { ...rendered, raw_subject: subjTpl, raw_body: bodyTpl, manager_name: mgrName, manager_email: mgrEmail, attachment };
    }

    function exportMasterRow(e, idx) {
        const mm = e.records.occupational_health || {}, ts = e.records.traffic_safety || {};
        return [idx + 1, e.full_name, e.service_unit, mm.exam_date || '', mm.duration_months || '', mm.valid_until || '', mm.conditional ? 'Da' : 'Nu', mm.scheduled_date || '', e.national_id, ts.exam_date || '', ts.duration_months || '', ts.valid_until || '', e.notes, e.job_title, e.department, e.email, e.phone];
    }

    const utf8Enc = new TextEncoder();

    function bytesToBase64(bytes) {
        const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || 0);
        const chunkSize = 0x8000;
        let binary = '';
        for (let i = 0; i < arr.length; i += chunkSize) {
            binary += String.fromCharCode.apply(null, arr.subarray(i, i + chunkSize));
        }
        return btoa(binary);
    }

    function wrapBase64(b64, lineLen = 76) {
        if (!b64) return '';
        const lines = [];
        for (let i = 0; i < b64.length; i += lineLen) {
            lines.push(b64.slice(i, i + lineLen));
        }
        return lines.join('\r\n');
    }

    function encodeMimeHeader(value) {
        const clean = String(value ?? '').replace(/[\r\n]+/g, ' ');
        if (/^[\x20-\x7E]*$/.test(clean)) return clean;
        const encodedWords = [];
        let cur = '';
        let curBytes = 0;
        for (const ch of clean) {
            const chBytes = utf8Enc.encode(ch).length;
            if (cur && curBytes + chBytes > 42) {
                encodedWords.push(`=?UTF-8?B?${bytesToBase64(utf8Enc.encode(cur))}?=`);
                cur = ch;
                curBytes = chBytes;
            } else {
                cur += ch;
                curBytes += chBytes;
            }
        }
        if (cur) {
            encodedWords.push(`=?UTF-8?B?${bytesToBase64(utf8Enc.encode(cur))}?=`);
        }
        return encodedWords.join('\r\n ');
    }

    function formatMimeFilenameParams(filename) {
        const safe = String(filename || 'attachment.xlsx').replace(/[\r\n"\\]+/g, '_');
        if (/^[\x20-\x7E]*$/.test(safe)) {
            return {
                ctParam: `name="${safe}"`,
                cdParam: `filename="${safe}"`
            };
        }
        const asciiFallback = (stripDiacritics(safe).replace(/[^\x20-\x7E]/g, '_') || 'attachment.xlsx').replace(/["\\]/g, '_');
        const utf8Pct = Array.from(utf8Enc.encode(safe))
            .map(b => ((b >= 0x41 && b <= 0x5a) || (b >= 0x61 && b <= 0x7a) || (b >= 0x30 && b <= 0x39) || b === 0x2d || b === 0x2e || b === 0x5f)
                ? String.fromCharCode(b)
                : `%${b.toString(16).toUpperCase().padStart(2, '0')}`)
            .join('');
        return {
            ctParam: `name="${asciiFallback}"`,
            cdParam: `filename="${asciiFallback}"; filename*=UTF-8''${utf8Pct}`
        };
    }

    function buildEmlWithAttachment({ from, to, subject, body, attachmentName, attachmentBytes }) {
        const boundary = `----=_WCT_Part_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
        const normBody = String(body ?? '').replace(/\r?\n/g, '\r\n');
        const bodyB64 = wrapBase64(bytesToBase64(utf8Enc.encode(normBody)));
        const attachB64 = wrapBase64(bytesToBase64(attachmentBytes));
        const { ctParam, cdParam } = formatMimeFilenameParams(attachmentName);

        return [
            `From: ${String(from || 'compliance@example.com').replace(/[\r\n]+/g, ' ')}`,
            `To: ${String(to || '').replace(/[\r\n]+/g, ' ')}`,
            `Subject: ${encodeMimeHeader(subject)}`,
            'MIME-Version: 1.0',
            'X-Unsent: 1',
            `Content-Type: multipart/mixed; boundary="${boundary}"`,
            '',
            `--${boundary}`,
            'Content-Type: text/plain; charset="utf-8"',
            'Content-Transfer-Encoding: base64',
            '',
            bodyB64,
            `--${boundary}`,
            `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; ${ctParam}`,
            'Content-Transfer-Encoding: base64',
            `Content-Disposition: attachment; ${cdParam}`,
            '',
            attachB64,
            `--${boundary}--`,
            ''
        ].join('\r\n');
    }

    window.WctDemoEngine = {
        parseCnp, parseContract, addMonths, parseDate, cleanFileName, formatFa,
        getDashboard() {
            const st = loadState();
            const emps = st.employees.map(enrichEmp);
            const active = emps.filter(e => e.contract_status === 'active');
            const tracks = st.tracks.map(tr => {
                const c = { overdue: 0, due_30: 0, due_60: 0, valid: 0, missing: 0, conditional: 0, enrolled: 0 };
                active.forEach(e => {
                    const r = e.records[tr.slug]; if (!r) return;
                    c.enrolled++; if (r.conditional) c.conditional++; c[r.state] = (c[r.state] || 0) + 1;
                });
                return { ...tr, counts: c };
            });
            const urgent = [];
            tracks.forEach(tr => active.forEach(e => {
                const r = e.records[tr.slug];
                if (r && ['overdue', 'due_30', 'due_60'].includes(r.state)) {
                    urgent.push({ employee_id: e.id, full_name: e.full_name, service_unit: e.service_unit, track_slug: tr.slug, track_label_en: tr.label_en, track_label_ro: tr.label_ro, duration_months: r.duration_months, valid_until: r.valid_until, scheduled_date: r.scheduled_date, conditional: r.conditional, days_left: r.days_left, state: r.state });
                }
            }));
            urgent.sort((a, b) => (a.days_left ?? 9999) - (b.days_left ?? 9999));

            const units = {};
            emps.forEach(e => {
                const u = e.service_unit || 'Unassigned';
                const b = units[u] || (units[u] = { service_unit: u, department: e.department, headcount: 0, active: 0, overdue: 0, due_30: 0, due_60: 0, valid: 0, short_cycle: 0 });
                b.headcount++;
                if (e.contract_status === 'active') {
                    b.active++;
                    Object.values(e.records).forEach(r => { if (b[r.state] != null) b[r.state]++; if (r.duration_months && r.duration_months <= 6) b.short_cycle++; });
                }
            });
            const unit_employees = {};
            emps.forEach(e => {
                if (e.contract_status === 'ended') return;
                const u = e.service_unit || 'Unassigned';
                (unit_employees[u] || (unit_employees[u] = [])).push({ id: e.id, full_name: e.full_name, email: e.email || '' });
            });
            Object.values(unit_employees).forEach(arr => arr.sort((a, b) => a.full_name.localeCompare(b.full_name)));
            return {
                summary: {
                    total_employees: emps.length,
                    active_employees: active.length,
                    suspended_employees: emps.filter(e => e.contract_status === 'suspended').length,
                    ended_employees: emps.filter(e => e.contract_status === 'ended').length,
                    overdue_checks: tracks.reduce((a, t) => a + t.counts.overdue, 0),
                    due_30_checks: tracks.reduce((a, t) => a + t.counts.due_30, 0),
                    due_60_checks: tracks.reduce((a, t) => a + t.counts.due_60, 0),
                    valid_checks: tracks.reduce((a, t) => a + t.counts.valid, 0),
                    active_campaigns: st.campaigns.filter(c => c.status === 'active').length
                },
                tracks,
                service_heatmap: Object.values(units).sort((a, b) => b.overdue - a.overdue || b.due_30 - a.due_30),
                urgent_items: urgent.slice(0, 15),
                campaigns: st.campaigns.map(c => ({ ...c, counts: { total: c.items.length, fa_ok_count: c.items.filter(x => x.fa_status === 'fa_ok').length, unapplied_fa_count: c.items.filter(x => x.fa_status === 'fa_ok' && !x.applied_to_master).length } })),
                contacts: st.contacts.map(c => ({ ...c, extra_recipients: normalizeExtraRecipients(c.extra_recipients || []) })),
                unit_employees,
                filters: {
                    departments: [...new Set(emps.map(e => e.department).filter(Boolean))].sort(),
                    service_units: [...new Set(emps.map(e => e.service_unit).filter(Boolean))].sort(),
                    job_titles: [...new Set(emps.map(e => e.job_title).filter(Boolean))].sort()
                },
                audit_recent: st.audit.slice(0, 20).map(a => ({ ...a, can_undo: (st.undoStack || []).some(u => u.audit_id === a.id) }))
            };
        },
        listEmployees(f = {}) {
            const q = (f.search || '').trim().toLowerCase();
            return loadState().employees.map(enrichEmp).filter(e => {
                if (f.department && e.department !== f.department) return false;
                if (f.service_unit && e.service_unit !== f.service_unit) return false;
                if (f.contract_status && e.contract_status !== f.contract_status) return false;
                if (q && !`${e.full_name} ${e.service_unit} ${e.department} ${e.job_title} ${e.email} ${e.national_id || ''} ${e.notes}`.toLowerCase().includes(q)) return false;
                if (f.track) {
                    const r = e.records[f.track];
                    if (!r) return f.state === 'missing';
                    if (f.state && r.state !== f.state) return false;
                    if (f.duration && String(r.duration_months) !== String(f.duration)) return false;
                } else if (f.state || f.duration) {
                    const recs = Object.values(e.records);
                    if (f.state && !recs.some(r => r.state === f.state)) return false;
                    if (f.duration && !recs.some(r => String(r.duration_months) === String(f.duration))) return false;
                }
                return true;
            });
        },
        saveEmployee(id, payload) {
            const st = loadState();
            const [cst, si] = parseContract(payload.notes);
            const rawSt = cleanWs(payload.contract_status);
            const manual = Boolean(payload.contract_status_manual);
            const finalStatus = (!rawSt || (rawSt === 'active' && !manual && cst !== 'active')) ? cst : rawSt;
            const rawSusp = cleanWs(payload.suspension_info);
            const finalSusp = rawSusp || (finalStatus === 'active' && cst !== 'active' ? '' : si);
            const { contract_status_manual: _ignored, ...cleanPayload } = payload;
            const recObj = {};
            for (const [k, r] of Object.entries(payload.records || {})) {
                const dur = parseInt(r.duration_months, 10) || null;
                const ex = parseDate(r.exam_date);
                const val = parseDate(r.valid_until) || (ex && dur ? addMonths(ex, dur) : null);
                if (ex || dur || val || r.scheduled_date || r.conditional) recObj[k] = { track_slug: k, exam_date: ex, duration_months: dur, valid_until: val, conditional: !!r.conditional, scheduled_date: parseDate(r.scheduled_date) };
            }
            if (id) {
                recordDemoUndo(st, 'EMP_UPDATE', `Updated employee ${payload.full_name}.`);
                const idx = st.employees.findIndex(x => x.id === Number(id));
                if (idx >= 0) st.employees[idx] = { ...st.employees[idx], ...cleanPayload, contract_status: finalStatus, suspension_info: finalSusp, records: recObj };
            } else {
                recordDemoUndo(st, 'EMP_CREATE', `Added employee ${payload.full_name}.`);
                st.employees.push({ id: st.nextEmpId++, ...cleanPayload, contract_status: finalStatus, suspension_info: finalSusp, records: recObj });
            }
            const su = cleanWs(cleanPayload.service_unit);
            if (su && !st.contacts.some(c => c.service_unit === su)) {
                st.contacts.push({ service_unit: su, manager_name: '', manager_email: '' });
            }
            saveState();
        },
        deleteEmployee(id) {
            const st = loadState();
            const emp = st.employees.find(e => e.id === Number(id));
            if (emp) recordDemoUndo(st, 'EMP_DELETE', `Removed employee ${emp.full_name}.`);
            st.employees = st.employees.filter(e => e.id !== Number(id));
            saveState();
        },
        getCampaign(id) {
            const st = loadState();
            const c = st.campaigns.find(x => x.id === Number(id));
            if (!c) return null;
            const byId = new Map(st.employees.map(e => [e.id, e]));
            return {
                ...c,
                items: c.items.map(it => {
                    const e = byId.get(it.employee_id) || {};
                    return { ...it, full_name: e.full_name || '', service_unit: e.service_unit || '', department: e.department || '', state: complianceState(it.snapshot_valid_until) };
                }).filter(it => it.full_name)
            };
        },
        previewCampaign(p) {
            const st = loadState();
            const m = st.employees.filter(e => {
                if (p.exclude_inactive && e.contract_status !== 'active') return false;
                const r = e.records[p.track_slug];
                if (!r || !r.valid_until || r.valid_until > p.date_to) return false;
                if (!p.include_overdue && r.valid_until < p.date_from) return false;
                return true;
            });
            return { count: m.length };
        },
        createCampaign(p) {
            const st = loadState();
            const matches = st.employees.filter(e => {
                if (p.exclude_inactive && e.contract_status !== 'active') return false;
                const r = e.records[p.track_slug];
                if (!r || !r.valid_until || r.valid_until > p.date_to) return false;
                if (!p.include_overdue && r.valid_until < p.date_from) return false;
                return true;
            });
            const items = matches.map(e => {
                const r = e.records[p.track_slug];
                return { id: st.nextItemId++, employee_id: e.id, track_slug: p.track_slug, snapshot_exam_date: r.exam_date, snapshot_duration: r.duration_months, snapshot_valid_until: r.valid_until, scheduled_date: r.scheduled_date, fa_status: r.scheduled_date ? 'to_notify' : 'pending', fa_note: '', applied_to_master: false };
            });
            const camp = { id: st.nextCampId++, name: p.name, track_slug: p.track_slug, date_from: p.date_from, date_to: p.date_to, include_overdue: Boolean(p.include_overdue), exclude_inactive: p.exclude_inactive !== false, status: 'active', items };
            recordDemoUndo(st, 'CAMPAIGN_CREATE', `Created cycle '${p.name}' (${items.length} staff).`);
            st.campaigns.unshift(camp);
            saveState();
            return this.getCampaign(camp.id);
        },
        deleteCampaign(id) {
            const st = loadState();
            const camp = st.campaigns.find(c => c.id === Number(id));
            if (camp) recordDemoUndo(st, 'CAMPAIGN_DELETE', `Deleted cycle '${camp.name}'.`);
            st.campaigns = st.campaigns.filter(c => c.id !== Number(id));
            const ovPrefix = `${Number(id)}:`;
            if (st.emailTemplates?.overrides) {
                Object.keys(st.emailTemplates.overrides).forEach(k => {
                    if (k.startsWith(ovPrefix)) delete st.emailTemplates.overrides[k];
                });
            }
            saveState();
        },
        updateCampaignItem(cid, iid, p) {
            const st = loadState();
            const c = st.campaigns.find(x => x.id === Number(cid));
            const it = c?.items.find(x => x.id === Number(iid));
            if (it) {
                if ('scheduled_date' in p) it.scheduled_date = p.scheduled_date || null;
                if ('fa_status' in p) it.fa_status = p.fa_status;
                if ('fa_note' in p) it.fa_note = p.fa_note;
                saveState();
            }
            return this.getCampaign(cid);
        },
        bulkUpdateCampaign(cid, p) {
            const st = loadState();
            const c = st.campaigns.find(x => x.id === Number(cid));
            const byId = new Map(st.employees.map(e => [e.id, e]));
            if (c && (p.scheduled_date || p.fa_status)) {
                let updatedCnt = 0;
                c.items.forEach(it => {
                    const emp = byId.get(it.employee_id);
                    if (p.service_unit && emp?.service_unit !== p.service_unit) return;
                    updatedCnt += 1;
                });
                if (updatedCnt > 0) {
                    recordDemoUndo(st, 'CAMPAIGN_BULK', `Bulk updated ${updatedCnt} item(s) in cycle #${cid}.`);
                    c.items.forEach(it => {
                        const emp = byId.get(it.employee_id);
                        if (p.service_unit && emp?.service_unit !== p.service_unit) return;
                        if (p.scheduled_date) it.scheduled_date = p.scheduled_date;
                        if (p.fa_status) it.fa_status = p.fa_status;
                    });
                    saveState();
                }
            }
            return this.getCampaign(cid);
        },
        applyCampaignFa(cid) {
            const st = loadState();
            const c = st.campaigns.find(x => x.id === Number(cid));
            const ready = (c?.items || []).filter(it => it.fa_status === 'fa_ok' && !it.applied_to_master && st.employees.some(e => e.id === it.employee_id));
            let applied = 0;
            if (ready.length > 0) {
                recordDemoUndo(st, 'APPLY_FA_MASTER', `Applied ${ready.length} completed FA record(s) to Master DB.`);
                ready.forEach(it => {
                    const emp = st.employees.find(e => e.id === it.employee_id);
                    if (emp) {
                        const r = emp.records[it.track_slug] || (emp.records[it.track_slug] = { track_slug: it.track_slug });
                        const dur = r.duration_months || it.snapshot_duration || 12;
                        const nex = it.scheduled_date || todayIso();
                        r.exam_date = nex;
                        r.valid_until = addMonths(nex, dur);
                        r.scheduled_date = null;
                        it.applied_to_master = true;
                        applied++;
                    }
                });
                saveState();
            }
            return { applied_count: applied, campaign: this.getCampaign(cid) };
        },
        async previewImport({ filename, arrayBuffer, sampleKind, sheetName }) {
            let matrix = [], sheets = [], selected = '';
            if (sampleKind === 'ro_master_xlsx') {
                const bytes = this.buildSampleMasterBytes();
                const parsed = await window.XlsxLite.readXlsx(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
                matrix = parsed.matrix; sheets = parsed.sheets; selected = parsed.selectedSheet;
                filename = 'sample_master_workforce_17col.xlsx';
            } else if (sampleKind === 'generic_certs_csv') {
                matrix = parseCsvMatrix(this.buildSampleGenericCsv());
                filename = 'sample_certifications.csv'; selected = filename;
            } else {
                const lower = filename.toLowerCase();
                if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
                    const parsed = await window.XlsxLite.readXlsx(arrayBuffer, sheetName);
                    matrix = parsed.matrix; sheets = parsed.sheets; selected = parsed.selectedSheet;
                } else if (lower.endsWith('.json')) {
                    const rawObj = JSON.parse(new TextDecoder().decode(new Uint8Array(arrayBuffer)));
                    const arr = Array.isArray(rawObj) ? rawObj : (rawObj.employees || rawObj.rows || rawObj.data || []);
                    const hdrs = arr.length ? Object.keys(arr[0]) : [];
                    matrix = [hdrs, ...arr.map(o => hdrs.map(h => o[h]))];
                    selected = filename;
                } else if (lower.endsWith('.db') || lower.endsWith('.sqlite') || lower.endsWith('.sqlite3')) {
                    throw new Error('.sqlite / .db binary files require the local Python backend (python app.py). Upload .xlsx, .csv, or .json in Browser Demo.');
                } else {
                    matrix = parseCsvMatrix(new TextDecoder().decode(new Uint8Array(arrayBuffer)));
                    selected = filename;
                }
            }
            const headers = (matrix[0] || []).map((h, i) => cleanWs(h) || `Column ${i + 1}`);
            const rows = matrix.slice(1).filter(r => r.some(c => cleanWs(c)));
            const detected = detectSchemaClient(headers, rows);
            return { filename, sheets, selected_source: selected, headers, rows, row_count: rows.length, ...detected };
        },
        commitImport(rows, headers, mappingSpec, mode) {
            const st = loadState();
            const res = applyMappingClient(headers, rows, mappingSpec);
            let inserted = 0, updated = 0, skipped = 0;
            recordDemoUndo(st, 'IMPORT_COMMIT', `Imported ${res.employees.length} rows (${mode || 'replace'} mode) in Browser Demo.`);
            if (mode !== 'merge') {
                st.tracks = res.tracks.map(tr => ({ ...tr, color: sanitizeHexColor(tr.color, '#059669') }));
                st.employees = [];
                st.campaigns = [];
                st.contacts = [];
                st.nextEmpId = 1;
                res.employees.forEach(e => {
                    e.id = st.nextEmpId++;
                    st.employees.push(e);
                    inserted++;
                });
            } else {
                res.tracks.forEach(tr => {
                    const exTr = st.tracks.find(t => t.slug === tr.slug);
                    if (exTr) {
                        if (tr.has_conditional) exTr.has_conditional = true;
                    } else {
                        st.tracks.push({ ...tr, color: sanitizeHexColor(tr.color, '#059669') });
                    }
                });
                const byCnp = new Map();
                const byNameUnit = new Map();
                const nameHits = new Map();
                st.employees.forEach(e => {
                    const cKey = parseCnp(e.national_id).digits || cleanWs(e.national_id);
                    if (cKey) byCnp.set(cKey, e);
                    const nKey = stripDiacritics(e.full_name || '').toLowerCase();
                    const uKey = stripDiacritics(e.service_unit || '').toLowerCase();
                    if (nKey && uKey) byNameUnit.set(`${nKey}\0${uKey}`, e);
                    if (nKey) (nameHits.get(nKey) || (nameHits.set(nKey, []), nameHits.get(nKey))).push(e);
                });
                const byUniqueName = new Map();
                nameHits.forEach((arr, nKey) => { if (arr.length === 1) byUniqueName.set(nKey, arr[0]); });

                res.employees.forEach(e => {
                    const rawName = cleanWs(e.full_name);
                    const rawUnit = cleanWs(e.service_unit);
                    const rawCnp = parseCnp(e.national_id).digits || cleanWs(e.national_id);
                    const nKey = stripDiacritics(rawName).toLowerCase();
                    const uKey = stripDiacritics(rawUnit).toLowerCase();
                    let target = null;
                    if (rawCnp && byCnp.has(rawCnp)) target = byCnp.get(rawCnp);
                    else if (nKey && uKey && byNameUnit.has(`${nKey}\0${uKey}`)) target = byNameUnit.get(`${nKey}\0${uKey}`);
                    else if (nKey && !uKey && byUniqueName.has(nKey)) target = byUniqueName.get(nKey);

                    if (target) {
                        if (rawName) target.full_name = rawName;
                        if (rawCnp) target.national_id = rawCnp;
                        if (rawUnit) target.service_unit = rawUnit;
                        if (cleanWs(e.department)) target.department = cleanWs(e.department);
                        if (cleanWs(e.job_title)) target.job_title = cleanWs(e.job_title);
                        if (cleanWs(e.email)) target.email = cleanWs(e.email);
                        if (cleanWs(e.phone)) target.phone = cleanWs(e.phone);
                        if (cleanWs(e.notes)) {
                            target.notes = cleanWs(e.notes);
                            target.contract_status = e.contract_status;
                            target.suspension_info = e.suspension_info;
                        }
                        Object.entries(e.records || {}).forEach(([slug, rec]) => {
                            target.records[slug] = { ...rec };
                        });
                        updated++;
                    } else if (!rawName) {
                        skipped++;
                    } else {
                        e.id = st.nextEmpId++;
                        st.employees.push(e);
                        inserted++;
                    }
                });
            }
            const units = [...new Set(st.employees.map(e => e.service_unit).filter(Boolean))];
            units.forEach(u => {
                if (!st.contacts.some(c => c.service_unit === u)) st.contacts.push({ service_unit: u, manager_name: '', manager_email: '' });
            });
            saveState();
            return { result: { inserted, updated, skipped, tracks: st.tracks.length }, hygiene: res.hygiene };
        },
        buildSampleMasterBytes() {
            const st = createSeedState();
            const hdr = ['Nr crt', 'Nume', 'Compartiment', 'Aptitudine', 'Durata', 'Valid', 'Cond.', 'Programare', 'Cnp', 'Siguranta', 'Durata', 'Valid', 'Observatii', 'Functie', 'Departament', 'Mail', 'Tel.'];
            const rows = [hdr];
            st.employees.slice(0, 30).forEach((e, idx) => {
                const mm = e.records.occupational_health || {};
                const ts = e.records.traffic_safety || {};
                rows.push([idx + 1, e.full_name, idx === 1 ? `  ${e.service_unit} ` : e.service_unit, mm.exam_date || '', mm.duration_months || '', mm.valid_until || '', mm.conditional ? 'Da' : 'Nu', mm.scheduled_date || '', e.national_id, ts.exam_date || '', ts.duration_months || '', ts.valid_until || '', e.notes, e.job_title, e.department, e.email, e.phone]);
            });
            return window.XlsxLite.writeXlsx([{
                name: 'Master_Workforce',
                rows,
                centerCols: [0, 3, 4, 5, 6, 7, 8, 9, 10, 11, 16]
            }], { dateFormat: 'dd.mm.yyyy' });
        },
        buildSampleGenericCsv() {
            return [
                'employee_name,service_unit,department,job_title,email,phone,security_cert,months,valid_until,notes',
                `Clara Bennett,Cloud Platform,Engineering,SRE Lead,clara.bennett@example.com,+40 700 201 101,${shiftIso(-390)},12,${shiftIso(-25)},Renewal overdue`,
                `Liam Carter,Cloud Platform,Engineering,DevOps Engineer,liam.carter@example.com,+40 700 201 102,${shiftIso(-350)},12,${shiftIso(15)},Scheduled next Tuesday`,
                `Hugo Silva,Security Operations,InfoSec,SOC Analyst,hugo.silva@example.com,+40 700 201 104,${shiftIso(-175)},6,${shiftIso(5)},Exam booked`
            ].join('\n');
        },
        exportCampaignBytes(cid, kind, lang) {
            const st = loadState();
            const camp = this.getCampaign(cid);
            if (!camp) return null;
            const dateFormat = lang === 'ro' ? 'dd.mm.yyyy' : 'yyyy-mm-dd';
            const tMeta = st.tracks.find(t => t.slug === camp.track_slug) || { slug: camp.track_slug, label_en: camp.track_slug, label_ro: camp.track_slug };
            if (kind === 'tracker_xlsx') {
                const tLbl = lang === 'ro' ? (tMeta.slug === 'occupational_health' ? 'Aptitudine' : tMeta.label_ro) : tMeta.label_en;
                const hdr = lang === 'ro' ? ['Nr crt', 'Nume', 'Compartiment', tLbl, 'Durata', 'Valid', 'Programare', 'FA'] : ['No.', 'Employee Name', 'Service / Unit', tLbl, 'Duration (mo)', 'Valid Until', 'Scheduled Date', 'FA / Status'];
                const rows = [hdr], styles = [[]];
                camp.items.forEach((it, idx) => {
                    rows.push([idx + 1, it.full_name, it.service_unit, it.snapshot_exam_date || '', it.snapshot_duration || '', it.snapshot_valid_until || '', it.scheduled_date || '', formatFa(it.fa_status, it.fa_note, lang)]);
                    const stVal = complianceState(it.snapshot_valid_until);
                    styles.push({ 5: stVal === 'overdue' ? 3 : (stVal === 'due_30' ? 4 : 0), 7: it.fa_status === 'fa_ok' ? 2 : 0 });
                });
                return {
                    bytes: window.XlsxLite.writeXlsx([{
                        name: 'Tracker',
                        rows,
                        styles,
                        centerCols: [0, 3, 4, 5, 6],
                        minWidths: { 0: 7, 1: 20, 2: 22, 3: 14, 4: 8, 5: 14, 6: 14, 7: 20 },
                        maxWidths: { 0: 8, 1: 26, 2: 28, 3: 15, 4: 10, 5: 15, 6: 15, 7: 24 }
                    }], { dateFormat }),
                    filename: `scheduling_tracker_${cid}.xlsx`,
                    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                };
            }
            const fallbackUnit = lang === 'ro' ? 'Nealocat' : 'Unassigned';
            const groups = {};
            camp.items.forEach(it => { const u = it.service_unit || fallbackUnit; (groups[u] || (groups[u] = [])).push(it); });
            if (kind === 'signoff_multisheet') {
                const sheets = [{ name: lang === 'ro' ? 'Centralizator' : 'Master_List', ...makeSignoffRows(camp.items, tMeta, lang) }];
                Object.keys(groups).sort().forEach(u => sheets.push({ name: u, ...makeSignoffRows(groups[u], tMeta, lang) }));
                return { bytes: window.XlsxLite.writeXlsx(sheets, { dateFormat }), filename: `signoff_multisheet_${cid}.xlsx`, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
            }
            if (kind === 'split_zip') {
                const seen = new Set();
                const files = Object.keys(groups).sort().map(u => {
                    const base = cleanFileName(u);
                    let fname = `${base}.xlsx`;
                    let c = 1;
                    while (seen.has(fname.toLowerCase())) {
                        fname = `${base}_${c}.xlsx`;
                        c += 1;
                    }
                    seen.add(fname.toLowerCase());
                    return { name: fname, data: window.XlsxLite.writeXlsx([{ name: u, ...makeSignoffRows(groups[u], tMeta, lang) }], { dateFormat }) };
                });
                return { bytes: window.XlsxLite.buildZip(files), filename: `split_by_service_${cid}.zip`, mime: 'application/zip' };
            }
            if (kind === 'eml_zip') {
                const previews = this.dispatchPreview(cid, lang);
                const seen = new Set();
                const files = previews.map(p => {
                    const grp = groups[p.service_unit] || [];
                    const base = cleanFileName(p.service_unit);
                    let emlName = `${base}.eml`;
                    let c = 1;
                    while (seen.has(emlName.toLowerCase())) {
                        emlName = `${base}_${c}.eml`;
                        c += 1;
                    }
                    seen.add(emlName.toLowerCase());
                    const xlsxBytes = window.XlsxLite.writeXlsx([{ name: p.service_unit, ...makeSignoffRows(grp, tMeta, lang) }], { dateFormat });
                    const msg = buildEmlWithAttachment({
                        from: 'compliance@example.com',
                        to: p.to_emails || p.manager_email,
                        subject: p.subject,
                        body: p.body,
                        attachmentName: p.attachment || `${base}.xlsx`,
                        attachmentBytes: xlsxBytes
                    });
                    return { name: emlName, data: msg };
                });
                return { bytes: window.XlsxLite.buildZip(files), filename: `service_email_drafts_${cid}.zip`, mime: 'application/zip' };
            }
            return null;
        },
        exportMasterBytes(lang, employeesOverride = null) {
            const st = loadState();
            const ro = lang === 'ro';
            const dateFormat = ro ? 'dd.mm.yyyy' : 'yyyy-mm-dd';
            const tracks = st.tracks || [];
            const slugs = tracks.map(t => t.slug);
            const hasDefaultPair = slugs.includes('occupational_health') && slugs.includes('traffic_safety');
            const list = Array.isArray(employeesOverride) ? employeesOverride : st.employees;

            if (hasDefaultPair) {
                const extraTracks = tracks.filter(t => t.slug !== 'occupational_health' && t.slug !== 'traffic_safety');
                const hdr = ro
                    ? ['Nr crt', 'Nume', 'Compartiment', 'Aptitudine', 'Durata', 'Valid', 'Cond.', 'Programare', 'Cnp', 'Siguranta', 'Durata', 'Valid', 'Observatii', 'Functie', 'Departament', 'Mail', 'Tel.']
                    : ['No.', 'Employee Name', 'Service Unit', 'Occupational Health', 'Duration (mo)', 'Valid Until', 'Conditional', 'Scheduled Date', 'National ID', 'Traffic Safety', 'Duration (mo)', 'Valid Until', 'Notes', 'Job Title', 'Division', 'Email', 'Phone'];
                const extraMeta = [];
                const extraCenterCols = [];
                extraTracks.forEach(et => {
                    const lbl = ro ? (et.label_ro || et.label_en) : (et.label_en || et.slug);
                    const baseIdx = hdr.length;
                    const validCol = baseIdx + 2;
                    hdr.push(lbl, ro ? `${lbl} Durata` : `${lbl} Duration`, `${lbl} Valid`);
                    extraCenterCols.push(baseIdx, baseIdx + 1, validCol);
                    if (et.has_conditional) {
                        hdr.push(`${lbl} Cond.`);
                        extraCenterCols.push(baseIdx + 3);
                    }
                    extraMeta.push({ et, validCol });
                });
                const rows = [hdr], styles = [[]];
                list.forEach((e, idx) => {
                    const mm = (e.records || {}).occupational_health || {};
                    const ts = (e.records || {}).traffic_safety || {};
                    const condTxt = mm.exam_date || mm.valid_until ? (mm.conditional ? (ro ? 'Da' : 'Yes') : (ro ? 'Nu' : 'No')) : '';
                    const row = [
                        idx + 1, e.full_name, e.service_unit, mm.exam_date || '', mm.duration_months || '', mm.valid_until || '',
                        condTxt, mm.scheduled_date || '', e.national_id || '', ts.exam_date || '', ts.duration_months || '',
                        ts.valid_until || '', e.notes || '', e.job_title || '', e.department || '', e.email || '', e.phone || ''
                    ];
                    const rowStyle = {};
                    if (mm.valid_until) {
                        const s = complianceState(mm.valid_until);
                        if (s === 'overdue') rowStyle[5] = 3;
                        else if (s === 'due_30') rowStyle[5] = 4;
                    }
                    if (ts.valid_until) {
                        const s = complianceState(ts.valid_until);
                        if (s === 'overdue') rowStyle[11] = 3;
                        else if (s === 'due_30') rowStyle[11] = 4;
                    }
                    extraMeta.forEach(({ et, validCol }) => {
                        const er = (e.records || {})[et.slug] || {};
                        row.push(er.exam_date || '', er.duration_months || '', er.valid_until || '');
                        if (et.has_conditional) row.push(er.exam_date || er.valid_until ? (er.conditional ? (ro ? 'Da' : 'Yes') : (ro ? 'Nu' : 'No')) : '');
                        if (er.valid_until) {
                            const s = complianceState(er.valid_until);
                            if (s === 'overdue') rowStyle[validCol] = 3;
                            else if (s === 'due_30') rowStyle[validCol] = 4;
                        }
                    });
                    rows.push(row);
                    styles.push(rowStyle);
                });
                return window.XlsxLite.writeXlsx([{
                    name: 'Master_Workforce',
                    rows,
                    styles,
                    centerCols: [0, 3, 4, 5, 6, 7, 8, 9, 10, 11, 16, ...extraCenterCols],
                    minWidths: { 0: 7, 1: 18, 2: 20, 3: 14, 4: 8, 5: 14, 6: 8, 7: 14, 8: 15, 9: 14, 10: 8, 11: 14, 12: 18, 13: 16, 14: 18, 15: 20, 16: 13 },
                    maxWidths: { 0: 8, 1: 22, 2: 24, 3: 15, 4: 9, 5: 15, 6: 9, 7: 15, 8: 16, 9: 15, 10: 9, 11: 15, 12: 24, 13: 20, 14: 22, 15: 24, 16: 15 }
                }], { dateFormat });
            }

            const hdr = ro
                ? ['Nr crt', 'Nume', 'Compartiment', 'Departament', 'Functie', 'Cnp', 'Mail', 'Tel.', 'Observatii']
                : ['No.', 'Employee Name', 'Service Unit', 'Division', 'Job Title', 'National ID', 'Email', 'Phone', 'Notes'];
            const trMeta = [];
            const customCenterCols = [0, 5, 7];
            tracks.forEach(tr => {
                const lbl = ro ? (tr.label_ro || tr.label_en) : (tr.label_en || tr.slug);
                const baseIdx = hdr.length;
                const validCol = baseIdx + 2;
                hdr.push(lbl, ro ? 'Durata' : 'Duration (mo)', ro ? 'Valid' : 'Valid Until');
                customCenterCols.push(baseIdx, baseIdx + 1, validCol);
                if (tr.has_conditional) {
                    hdr.push(`${lbl} Cond.`);
                    customCenterCols.push(baseIdx + 3);
                }
                trMeta.push({ tr, validCol });
            });
            const rows = [hdr], styles = [[]];
            list.forEach((e, idx) => {
                const row = [idx + 1, e.full_name, e.service_unit, e.department || '', e.job_title || '', e.national_id || '', e.email || '', e.phone || '', e.notes || ''];
                const rowStyle = {};
                trMeta.forEach(({ tr, validCol }) => {
                    const rec = (e.records || {})[tr.slug] || {};
                    row.push(rec.exam_date || '', rec.duration_months || '', rec.valid_until || '');
                    if (tr.has_conditional) row.push(rec.exam_date || rec.valid_until ? (rec.conditional ? (ro ? 'Da' : 'Yes') : (ro ? 'Nu' : 'No')) : '');
                    if (rec.valid_until) {
                        const s = complianceState(rec.valid_until);
                        if (s === 'overdue') rowStyle[validCol] = 3;
                        else if (s === 'due_30') rowStyle[validCol] = 4;
                    }
                });
                rows.push(row);
                styles.push(rowStyle);
            });
            return window.XlsxLite.writeXlsx([{
                name: 'Master_Workforce',
                rows,
                styles,
                centerCols: customCenterCols,
                minWidths: { 0: 7, 1: 18, 2: 20 }
            }], { dateFormat });
        },
        getEmailTemplates(lang, cid = null) {
            const st = loadState();
            const l = lang === 'ro' ? 'ro' : 'en';
            const g = st.emailTemplates?.global?.[l];
            const globalObj = g ? { subject: g.subject, body: g.body, is_custom: true } : { subject: '', body: '', is_custom: false };
            const overrides = {};
            if (cid != null) {
                const prefix = `${Number(cid)}:${l}:`;
                Object.entries(st.emailTemplates?.overrides || {}).forEach(([k, v]) => {
                    if (k.startsWith(prefix)) overrides[k.slice(prefix.length)] = { subject: v.subject, body: v.body };
                });
            }
            return { default: defaultEmailTemplate(l), global: globalObj, overrides, variables: EMAIL_TEMPLATE_VARIABLES };
        },
        saveGlobalEmailTemplate(lang, subject, body, reset = false) {
            const st = loadState();
            const l = lang === 'ro' ? 'ro' : 'en';
            if (!st.emailTemplates) st.emailTemplates = { global: {}, overrides: {} };
            if (reset || (!String(subject || '').trim() && !String(body || '').trim())) {
                delete st.emailTemplates.global[l];
            } else {
                st.emailTemplates.global[l] = { subject: String(subject || ''), body: String(body || '') };
            }
            saveState();
            return this.getEmailTemplates(l);
        },
        saveServiceEmailOverride(cid, lang, serviceUnit, subject, body, reset = false) {
            const st = loadState();
            const l = lang === 'ro' ? 'ro' : 'en';
            const unit = cleanWs(serviceUnit);
            if (!st.emailTemplates) st.emailTemplates = { global: {}, overrides: {} };
            const key = `${Number(cid)}:${l}:${unit}`;
            if (reset || (!String(subject || '').trim() && !String(body || '').trim())) {
                delete st.emailTemplates.overrides[key];
            } else {
                st.emailTemplates.overrides[key] = { subject: String(subject || ''), body: String(body || '') };
            }
            saveState();
            return this.getEmailTemplates(l, cid);
        },
        dispatchPreview(cid, lang) {
            const camp = this.getCampaign(cid);
            if (!camp) return [];
            const st = loadState();
            const l = lang === 'ro' ? 'ro' : 'en';
            const tMeta = st.tracks.find(t => t.slug === camp.track_slug) || { slug: camp.track_slug, label_en: camp.track_slug, label_ro: camp.track_slug };
            const cMap = new Map(st.contacts.map(c => [c.service_unit, c]));
            const tpl = this.getEmailTemplates(l, cid);
            const globalTpl = tpl.global.is_custom ? tpl.global : null;
            const groups = {};
            camp.items.forEach(it => { const u = it.service_unit || (l === 'ro' ? 'Nealocat' : 'Unassigned'); (groups[u] || (groups[u] = [])).push(it); });
            return Object.keys(groups).sort().map(u => {
                const grp = groups[u];
                const ct = cMap.get(u) || {};
                const ov = tpl.overrides[u] || null;
                const built = buildServiceEmail(u, camp, grp, tMeta, ct, l, globalTpl, ov);
                const toList = collectContactEmails(ct, u);
                return {
                    service_unit: u,
                    manager_name: ct.manager_name || '',
                    manager_email: ct.manager_email || '',
                    extra_recipients: normalizeExtraRecipients(ct.extra_recipients || []),
                    to_emails: toList.join(', '),
                    recipient_count: toList.length,
                    count: grp.length,
                    attachment: built.attachment,
                    subject: built.subject,
                    body: built.body,
                    is_custom: Boolean(ov),
                    raw_subject: built.raw_subject,
                    raw_body: built.raw_body
                };
            });
        },
        saveContacts(contacts) {
            const st = loadState();
            recordDemoUndo(st, 'CONTACTS_UPDATE', `Updated ${contacts.length} service contact(s).`);
            st.contacts = contacts.map(c => ({
                service_unit: cleanWs(c.service_unit),
                manager_name: cleanWs(c.manager_name),
                manager_email: cleanWs(c.manager_email),
                extra_recipients: normalizeExtraRecipients(c.extra_recipients || [])
            }));
            saveState();
        },
        deleteContact(unit) {
            const st = loadState();
            const before = st.contacts.length;
            if (st.contacts.some(c => c.service_unit === unit)) recordDemoUndo(st, 'CONTACT_DELETE', `Removed service contact '${unit}'.`);
            st.contacts = st.contacts.filter(c => c.service_unit !== unit);
            saveState();
            return st.contacts.length < before;
        },
        pruneUnusedContacts() {
            const st = loadState();
            const activeUnits = new Set(st.employees.map(e => e.service_unit).filter(Boolean));
            const kept = st.contacts.filter(c => activeUnits.has(c.service_unit));
            const removed = st.contacts.length - kept.length;
            if (removed > 0) {
                recordDemoUndo(st, 'CONTACTS_PRUNE', `Removed ${removed} unused service unit contact(s).`);
                st.contacts = kept;
                saveState();
            }
            return removed;
        },
        undo(auditId = null) {
            const st = loadState();
            const stack = st.undoStack || [];
            const idx = auditId != null ? stack.findIndex(u => u.audit_id === Number(auditId)) : 0;
            if (idx < 0 || !stack[idx]) throw new Error('No undo snapshot available.');
            const entry = stack[idx];
            const snap = entry.snap;
            st.tracks = snap.tracks;
            st.employees = snap.employees;
            st.campaigns = snap.campaigns;
            st.contacts = snap.contacts;
            st.nextEmpId = snap.nextEmpId;
            st.nextCampId = snap.nextCampId;
            st.nextItemId = snap.nextItemId;
            st.undoStack = stack.slice(idx + 1);
            st.audit.unshift({ id: Date.now(), ts: Date.now() / 1000, action: 'UNDO_RESTORE', summary: `Reverted: ${entry.summary}` });
            saveState();
            return { undone_summary: entry.summary, employees_count: st.employees.length };
        },
        addTrack(t) {
            const st = loadState();
            const slug = t.label_en.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'compliance';
            const color = sanitizeHexColor(t.color, '#059669');
            recordDemoUndo(st, 'TRACK_UPSERT', `Saved track '${t.label_en}'.`);
            const existing = st.tracks.find(x => x.slug === slug);
            if (existing) {
                existing.label_en = t.label_en;
                existing.label_ro = t.label_ro || t.label_en;
                existing.color = color;
                existing.has_conditional = !!t.has_conditional;
                saveState();
                return existing;
            }
            const tr = { slug, label_en: t.label_en, label_ro: t.label_ro || t.label_en, color, has_conditional: !!t.has_conditional };
            st.tracks.push(tr);
            saveState();
            return tr;
        },
        deleteTrack(slug) {
            const st = loadState();
            recordDemoUndo(st, 'TRACK_DELETE', `Deleted track '${slug}'.`);
            st.tracks = st.tracks.filter(t => t.slug !== slug);
            saveState();
        },
        resetDemo() {
            const st = loadState();
            recordDemoUndo(st, 'SEED_DEMO', 'Reset workspace to 64 synthetic employees.');
            const prevAudit = st.audit;
            const prevUndo = st.undoStack;
            memState = createSeedState();
            memState.audit = prevAudit;
            memState.undoStack = prevUndo;
            saveState();
            return memState;
        }
    };
})();
