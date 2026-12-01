/* Zero-dependency pure-JS ZIP + OOXML (.xlsx) reader & writer for static browser parity. */

(function () {
    const CRC_TABLE = (() => {
        const tbl = new Uint32Array(256);
        for (let i = 0; i < 256; i++) {
            let c = i;
            for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
            tbl[i] = c >>> 0;
        }
        return tbl;
    })();

    const enc = new TextEncoder();
    const dec = new TextDecoder('utf-8');

    function crc32(bytes) {
        let c = 0xffffffff;
        for (let i = 0; i < bytes.length; i++) {
            c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
        }
        return (c ^ 0xffffffff) >>> 0;
    }

    function escXml(s) {
        return String(s ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
    }

    function safeText(v) {
        if (v == null || typeof v === 'number' || typeof v === 'boolean') return v;
        const s = String(v);
        return s && /^[=+\-@]/.test(s) ? `'${s}` : s;
    }

    function isoDateToExcelSerial(val) {
        if (typeof val !== 'string') return null;
        const m = val.trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
        if (!m) return null;
        const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
        if (y < 1900 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
        const dt = new Date(Date.UTC(y, mo - 1, d));
        if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
        return Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
    }

    function colLetters(idx) {
        let n = idx + 1;
        let out = '';
        while (n > 0) {
            const rem = (n - 1) % 26;
            out = String.fromCharCode(65 + rem) + out;
            n = Math.floor((n - 1) / 26);
        }
        return out;
    }

    function colIndexFromRef(ref) {
        const m = String(ref || '').match(/^([A-Z]+)/i);
        if (!m) return 0;
        let acc = 0;
        for (const ch of m[1].toUpperCase()) {
            acc = acc * 26 + (ch.charCodeAt(0) - 64);
        }
        return acc - 1;
    }

    function buildZip(entries) {
        const fileParts = [];
        const centralParts = [];
        let offset = 0;

        for (const ent of entries) {
            const nameBytes = enc.encode(ent.name);
            const data = ent.data instanceof Uint8Array ? ent.data : enc.encode(String(ent.data || ''));
            const crc = crc32(data);

            const lfh = new Uint8Array(30 + nameBytes.length);
            const lv = new DataView(lfh.buffer);
            lv.setUint32(0, 0x04034b50, true);
            lv.setUint16(4, 20, true);
            lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
            lv.setUint16(8, 0, true); // Store (uncompressed)
            lv.setUint16(10, 0, true);
            lv.setUint16(12, 0x5421, true);
            lv.setUint32(14, crc, true);
            lv.setUint32(18, data.length, true);
            lv.setUint32(22, data.length, true);
            lv.setUint16(26, nameBytes.length, true);
            lv.setUint16(28, 0, true);
            lfh.set(nameBytes, 30);

            const cdh = new Uint8Array(46 + nameBytes.length);
            const cv = new DataView(cdh.buffer);
            cv.setUint32(0, 0x02014b50, true);
            cv.setUint16(4, 20, true);
            cv.setUint16(6, 20, true);
            cv.setUint16(8, 0x0800, true);
            cv.setUint16(10, 0, true);
            cv.setUint16(12, 0, true);
            cv.setUint16(14, 0x5421, true);
            cv.setUint32(16, crc, true);
            cv.setUint32(20, data.length, true);
            cv.setUint32(24, data.length, true);
            cv.setUint16(28, nameBytes.length, true);
            cv.setUint16(30, 0, true);
            cv.setUint16(32, 0, true);
            cv.setUint16(34, 0, true);
            cv.setUint16(36, 0, true);
            cv.setUint32(38, 0, true);
            cv.setUint32(42, offset, true);
            cdh.set(nameBytes, 46);

            fileParts.push(lfh, data);
            centralParts.push(cdh);
            offset += lfh.length + data.length;
        }

        const cdSize = centralParts.reduce((a, b) => a + b.length, 0);
        const eocd = new Uint8Array(22);
        const ev = new DataView(eocd.buffer);
        ev.setUint32(0, 0x06054b50, true);
        ev.setUint16(4, 0, true);
        ev.setUint16(6, 0, true);
        ev.setUint16(8, entries.length, true);
        ev.setUint16(10, entries.length, true);
        ev.setUint32(12, cdSize, true);
        ev.setUint32(16, offset, true);
        ev.setUint16(20, 0, true);

        const totalLen = offset + cdSize + eocd.length;
        const out = new Uint8Array(totalLen);
        let pos = 0;
        for (const p of fileParts) { out.set(p, pos); pos += p.length; }
        for (const p of centralParts) { out.set(p, pos); pos += p.length; }
        out.set(eocd, pos);
        return out;
    }

    async function readZipEntries(arrayBuffer) {
        const bytes = new Uint8Array(arrayBuffer);
        const view = new DataView(arrayBuffer);
        let eocdOffset = -1;
        for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65558); i--) {
            if (view.getUint32(i, true) === 0x06054b50) {
                eocdOffset = i;
                break;
            }
        }
        if (eocdOffset < 0) throw new Error('Invalid ZIP / XLSX archive.');

        const totalEntries = view.getUint16(eocdOffset + 10, true);
        let cdOffset = view.getUint32(eocdOffset + 16, true);
        const map = new Map();

        for (let e = 0; e < totalEntries; e++) {
            if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
            const method = view.getUint16(cdOffset + 10, true);
            const compSize = view.getUint32(cdOffset + 20, true);
            const nameLen = view.getUint16(cdOffset + 28, true);
            const extraLen = view.getUint16(cdOffset + 30, true);
            const commentLen = view.getUint16(cdOffset + 32, true);
            const lfhOffset = view.getUint32(cdOffset + 42, true);
            const name = dec.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));

            const lfhNameLen = view.getUint16(lfhOffset + 26, true);
            const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
            const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
            const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

            let unpacked;
            if (method === 0) {
                unpacked = rawSlice;
            } else if (method === 8 && typeof DecompressionStream !== 'undefined') {
                const ds = new DecompressionStream('deflate-raw');
                const writer = ds.writable.getWriter();
                writer.write(rawSlice);
                writer.close();
                const ab = await new Response(ds.readable).arrayBuffer();
                unpacked = new Uint8Array(ab);
            } else {
                throw new Error('Browser does not support deflate decompression for .xlsx');
            }
            map.set(name.replace(/^\/+/, ''), unpacked);
            cdOffset += 46 + nameLen + extraLen + commentLen;
        }
        return map;
    }

    async function readXlsx(arrayBuffer, preferredSheet = null) {
        const entries = await readZipEntries(arrayBuffer);
        const parser = new DOMParser();

        const sharedStrings = [];
        if (entries.has('xl/sharedStrings.xml')) {
            const ssDoc = parser.parseFromString(dec.decode(entries.get('xl/sharedStrings.xml')), 'application/xml');
            ssDoc.querySelectorAll('si').forEach(si => {
                const parts = [];
                si.querySelectorAll('t').forEach(t => parts.push(t.textContent || ''));
                sharedStrings.push(parts.join(''));
            });
        }

        const relMap = {};
        if (entries.has('xl/_rels/workbook.xml.rels')) {
            const relDoc = parser.parseFromString(dec.decode(entries.get('xl/_rels/workbook.xml.rels')), 'application/xml');
            relDoc.querySelectorAll('Relationship').forEach(r => {
                let target = r.getAttribute('Target') || '';
                target = target.replace(/^\/+/, '');
                if (!target.startsWith('xl/')) target = `xl/${target}`;
                relMap[r.getAttribute('Id')] = target;
            });
        }

        const sheetsInfo = [];
        if (entries.has('xl/workbook.xml')) {
            const wbDoc = parser.parseFromString(dec.decode(entries.get('xl/workbook.xml')), 'application/xml');
            wbDoc.querySelectorAll('sheet').forEach((sh, i) => {
                const name = sh.getAttribute('name') || `Sheet${i + 1}`;
                const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
                const path = relMap[rid] || `xl/worksheets/sheet${i + 1}.xml`;
                sheetsInfo.push({ name, path });
            });
        }

        const sheetNames = sheetsInfo.map(s => s.name);
        let chosen = sheetsInfo.find(s => s.name === preferredSheet) || sheetsInfo[0];
        if (!chosen || !entries.has(chosen.path)) {
            return { sheets: sheetNames, selectedSheet: '', matrix: [] };
        }

        const shDoc = parser.parseFromString(dec.decode(entries.get(chosen.path)), 'application/xml');
        const matrix = [];
        shDoc.querySelectorAll('sheetData > row').forEach(rowEl => {
            const rowVals = [];
            let curIdx = 0;
            rowEl.querySelectorAll('c').forEach(cEl => {
                const ref = cEl.getAttribute('r');
                const idx = ref ? colIndexFromRef(ref) : curIdx;
                while (rowVals.length < idx) rowVals.push(null);
                const t = cEl.getAttribute('t') || 'n';
                let val = null;
                if (t === 's') {
                    const idxTxt = cEl.querySelector('v')?.textContent;
                    val = idxTxt != null ? (sharedStrings[Number(idxTxt)] ?? '') : '';
                } else if (t === 'inlineStr') {
                    val = cEl.querySelector('is t')?.textContent ?? cEl.textContent ?? '';
                } else if (t === 'b') {
                    val = cEl.querySelector('v')?.textContent === '1';
                } else {
                    const raw = cEl.querySelector('v')?.textContent;
                    if (raw != null && raw !== '') {
                        const num = Number(raw);
                        val = Number.isNaN(num) ? raw : num;
                    }
                }
                rowVals[idx] = val;
                curIdx = idx + 1;
            });
            matrix.push(rowVals);
        });
        return { sheets: sheetNames, selectedSheet: chosen.name, matrix };
    }

    function buildStylesXml(dateFormat = 'dd.mm.yyyy') {
        // Style 0: Excel default; 1: Header; 2..7: Left/Center body (default, Green, Red, Amber); 8..11: Centered Date styles
        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="${escXml(dateFormat)}"/>
  </numFmts>
  <fonts count="5">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF991B1B"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border/>
    <border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="12">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="3" fillId="4" borderId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="4" fillId="5" borderId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>`;
    }

    function estimateWrappedLines(text, colWidth) {
        const usable = Math.max(6, Math.floor(colWidth) - 2);
        const s = String(text ?? '');
        if (!s) return 1;
        let total = 0;
        for (const para of s.split(/\r?\n/)) {
            const trimmed = para.trim();
            if (!trimmed) {
                total += 1;
                continue;
            }
            let lines = 1;
            let lineLen = 0;
            for (const word of trimmed.split(/\s+/)) {
                const wLen = word.length;
                if (wLen > usable) {
                    if (lineLen > 0) {
                        lines += 1;
                        lineLen = 0;
                    }
                    const chunks = Math.ceil(wLen / usable);
                    lines += Math.max(0, chunks - 1);
                    lineLen = wLen % usable || usable;
                } else if (lineLen === 0) {
                    lineLen = wLen;
                } else if (lineLen + 1 + wLen <= usable) {
                    lineLen += 1 + wLen;
                } else {
                    lines += 1;
                    lineLen = wLen;
                }
            }
            total += lines;
        }
        return Math.max(1, total);
    }

    function buildWorksheetXml(sheet) {
        const rows = sheet.rows || [];
        const styles = sheet.styles || [];
        const centerSet = new Set(sheet.centerCols || [0]);
        const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 1);
        const colWidths = Array.from({ length: maxCols }, (_, ci) => {
            let max = 10;
            let hasDate = false;
            for (let ri = 0; ri < rows.length; ri++) {
                const raw = rows[ri][ci];
                if (ri > 0 && isoDateToExcelSerial(raw) !== null) hasDate = true;
                const len = String(raw ?? '').length;
                if (len > max) max = len;
            }
            const cap = sheet.maxWidths?.[ci] || (maxCols >= 12 ? 22 : 28);
            const floor = Math.max(sheet.minWidths?.[ci] || 10, hasDate ? 14 : 10);
            return Math.min(cap, Math.max(floor, max + 3));
        });

        const colsXml = colWidths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
        const rowsXml = rows.map((row, rIdx) => {
            const rowStyles = styles[rIdx] || [];
            let maxLines = 1;
            for (let cIdx = 0; cIdx < maxCols; cIdx++) {
                const raw = row[cIdx];
                const isDate = rIdx > 0 && isoDateToExcelSerial(raw) !== null;
                const lines = isDate ? 1 : estimateWrappedLines(raw, colWidths[cIdx]);
                if (lines > maxLines) maxLines = lines;
            }
            const rowHeight = rIdx === 0 ? Math.max(28, maxLines * 15 + 8) : Math.max(22, maxLines * 15 + 6);
            const cellsXml = Array.from({ length: maxCols }, (_, cIdx) => {
                const val = cIdx < row.length ? row[cIdx] : '';
                const ref = `${colLetters(cIdx)}${rIdx + 1}`;
                const hint = rowStyles[cIdx] ?? 0;
                const isCenter = centerSet.has(cIdx);
                if (rIdx === 0) {
                    const txt = safeText(val == null ? '' : val);
                    return `<c r="${ref}" t="inlineStr" s="1"><is><t>${escXml(txt)}</t></is></c>`;
                }
                if (typeof val === 'number' && Number.isFinite(val)) {
                    const bodyStyle = hint === 2 ? (isCenter ? 5 : 4) : (hint === 3 ? 6 : (hint === 4 ? 7 : (isCenter ? 3 : 2)));
                    return `<c r="${ref}" s="${bodyStyle}"><v>${val}</v></c>`;
                }
                const serial = isoDateToExcelSerial(val);
                if (serial !== null) {
                    const dateStyle = hint === 2 ? 9 : (hint === 3 ? 10 : (hint === 4 ? 11 : 8));
                    return `<c r="${ref}" s="${dateStyle}"><v>${serial}</v></c>`;
                }
                const bodyStyle = hint === 2 ? (isCenter ? 5 : 4) : (hint === 3 ? 6 : (hint === 4 ? 7 : (isCenter ? 3 : 2)));
                const txt = safeText(val == null ? '' : val);
                return `<c r="${ref}" t="inlineStr" s="${bodyStyle}"><is><t>${escXml(txt)}</t></is></c>`;
            }).join('');
            return `<row r="${rIdx + 1}" ht="${rowHeight}" customHeight="1">${cellsXml}</row>`;
        }).join('');

        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols>${colsXml}</cols>
  <sheetData>${rowsXml}</sheetData>
  <autoFilter ref="A1:${colLetters(maxCols - 1)}${Math.max(1, rows.length)}"/>
</worksheet>`;
    }

    function writeXlsx(sheets, opts = {}) {
        const cleanSheets = sheets.map((s, idx) => ({
            name: String(s.name || `Sheet${idx + 1}`).replace(/[\\/?*\[\]:]/g, '').slice(0, 31) || `Sheet${idx + 1}`,
            rows: s.rows || [],
            styles: s.styles || [],
            centerCols: s.centerCols,
            minWidths: s.minWidths || {},
            maxWidths: s.maxWidths || {}
        }));

        const contentTypesOverrides = cleanSheets
            .map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
            .join('');
        const workbookSheets = cleanSheets
            .map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
            .join('');
        const wbRels = cleanSheets
            .map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`)
            .join('');

        const entries = [
            {
                name: '[Content_Types].xml',
                data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${contentTypesOverrides}</Types>`
            },
            {
                name: '_rels/.rels',
                data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
            },
            {
                name: 'xl/workbook.xml',
                data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${workbookSheets}</sheets></workbook>`
            },
            {
                name: 'xl/_rels/workbook.xml.rels',
                data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels}<Relationship Id="rId${cleanSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
            },
            { name: 'xl/styles.xml', data: buildStylesXml(opts.dateFormat || 'dd.mm.yyyy') }
        ];

        cleanSheets.forEach((s, i) => {
            entries.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: buildWorksheetXml(s) });
        });
        return buildZip(entries);
    }

    window.XlsxLite = { buildZip, readXlsx, writeXlsx };
})();
