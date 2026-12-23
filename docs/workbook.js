// ═════════════════════════════════════════════
// Your CPD log as an Excel file on this computer: writing it (with the same tabs as the
// Google Sheet), reading it back, and remembering which file it is. Nothing here touches
// the page. Saving to a file you picked needs Chrome or Edge on a computer.
// ═════════════════════════════════════════════
const Workbook = (function () {
	const isSupported = () => typeof window.showSaveFilePicker === 'function' && typeof window.showOpenFilePicker === 'function';
	const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
	const DELETED = 'Deleted', CHANGES = 'Changes';  // hidden tabs, so two computers' copies merge properly

	// ── A zip file (an .xlsx is one), stored without compression ──
	const crcTable = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
	const crc32 = bytes => { let c = 0xFFFFFFFF; for (let i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
	function zip(files) {
		const encoder = new TextEncoder(), parts = [], central = [];
		let offset = 0;
		for (const [name, text] of files) {
			const nameBytes = encoder.encode(name), data = encoder.encode(text), crc = crc32(data);
			const local = new DataView(new ArrayBuffer(30));
			local.setUint32(0, 0x04034b50, true); local.setUint16(4, 20, true); local.setUint16(6, 0x0800, true);
			local.setUint32(14, crc, true); local.setUint32(18, data.length, true); local.setUint32(22, data.length, true); local.setUint16(26, nameBytes.length, true);
			const dir = new DataView(new ArrayBuffer(46));
			dir.setUint32(0, 0x02014b50, true); dir.setUint16(4, 20, true); dir.setUint16(6, 20, true); dir.setUint16(8, 0x0800, true);
			dir.setUint32(16, crc, true); dir.setUint32(20, data.length, true); dir.setUint32(24, data.length, true); dir.setUint16(28, nameBytes.length, true); dir.setUint32(42, offset, true);
			parts.push(local, nameBytes, data);
			central.push(dir, nameBytes);
			offset += 30 + nameBytes.length + data.length;
		}
		const size = central.reduce((t, p) => t + p.byteLength, 0), end = new DataView(new ArrayBuffer(22));
		end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, size, true); end.setUint32(16, offset, true);
		return new Blob([...parts, ...central, end], { type: TYPE });
	}

	// ── The workbook ─────────────────────────────
	const escapeXml = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
	const letter = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
	const MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', LINKS_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	function sheetXml(headers, rows) {
		const rowsWithHeader = [headers].concat(rows);
		const widths = headers.map((h, i) => Math.min(60, Math.max(8, ...rowsWithHeader.map(r => String(r[i] ?? '').split('\n')[0].length + 2))));
		const cell = (v, r, c, head) => {
			const ref = letter(c) + r;
			if (v === '' || v === null || v === undefined) return '';
			if (typeof v === 'number' && isFinite(v)) return `<c r="${ref}"><v>${v}</v></c>`;
			const s = String(v);
			return `<c r="${ref}" t="inlineStr"${head ? ' s="1"' : ''}><is><t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ''}>${escapeXml(s)}</t></is></c>`;
		};
		return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${MAIN_NAMESPACE}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
			+ `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>`
			+ rowsWithHeader.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, r + 1, c, r === 0)).join('')}</row>`).join('')
			+ `</sheetData></worksheet>`;
	}
	// sheets: [{ name, headers, rows, hidden }]
	function build(sheets) {
		const files = [
			['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
			['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
			['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="${MAIN_NAMESPACE}" xmlns:r="${LINKS_NAMESPACE}"><sheets>${sheets.map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}"${s.hidden ? ' state="hidden"' : ''} r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
			['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
			['xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="${MAIN_NAMESPACE}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
		];
		sheets.forEach((s, i) => files.push([`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s.headers, s.rows)]));
		return zip(files);
	}

	// Everything the tracker keeps, as the Google Sheet's tabs, plus two hidden ones
	const names = cols => cols.map(c => c[0]);
	function fromData(saved) {
		const changes = [['Details', '', saved.stamps.settings || '']]
			.concat(Object.entries(saved.stamps.claims).map(([y, w]) => ['Claim', Number(y), w]))
			.concat(Object.entries(saved.stamps.reqs).map(([y, w]) => ['Requirements', Number(y), w]));
		return build([
			{ name: Sheet.ACTIVITIES, headers: names(Sheet.COLUMNS), rows: Object.values(saved.entries).sort((a, b) => a.date.localeCompare(b.date)).map(Sheet.row) },
			{ name: Sheet.CLAIMS, headers: names(Sheet.CLAIM_COLUMNS), rows: Sheet.claimRows(saved.claims) },
			{ name: Sheet.PLANS, headers: names(Sheet.PLAN_COLUMNS), rows: Sheet.planRows(saved.plans) },
			{ name: Sheet.SETTINGS, headers: names(Sheet.SETTING_COLUMNS), rows: Sheet.settingRows(saved.settings) },
			{ name: Sheet.REQUIREMENTS, headers: names(Sheet.REQUIREMENT_COLUMNS), rows: Sheet.requirementRows(saved.reqs) },
			{ name: DELETED, headers: ['Entry ID', 'Deleted'], rows: Object.entries(saved.deleted), hidden: true },
			{ name: CHANGES, headers: ['What', 'Year', 'Changed'], rows: changes, hidden: true },
		]);
	}

	// A workbook this tracker wrote (here or on another computer), as a backup to merge,
	// or null if it isn't one
	function toBackup(sheets) {
		const table = name => {
			const sh = sheets.find(s => s.name === name);
			if (!sh) return null;
			const rows = {}, colOf = ref => ref.replace(/\d+/g, ''), rowOf = ref => Number(ref.replace(/[A-Z]+/g, ''));
			const index = l => [...l].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
			for (const [ref, v] of Object.entries(sh.cells)) { const r = rowOf(ref); (rows[r] = rows[r] || [])[index(colOf(ref))] = v; }
			const nums = Object.keys(rows).map(Number).sort((a, b) => a - b);
			if (!nums.length) return { headers: [], rows: [] };
			const headers = (rows[nums[0]] || []).map(h => String(h ?? ''));
			return { headers, rows: nums.slice(1).map(n => headers.map((h, i) => rows[n][i] ?? '')) };
		};
		const acts = table(Sheet.ACTIVITIES);
		if (!acts || !acts.headers.includes('Entry ID')) return null;
		const stamps = { settings: '', claims: {}, reqs: {} }, deleted = {};
		const ch = table(CHANGES);
		for (const r of (ch && ch.rows) || []) {
			const [what, y, when] = r.map(v => String(v ?? ''));
			if (what === 'Details') stamps.settings = when;
			else if (what === 'Claim' && y) stamps.claims[y] = when;
			else if (what === 'Requirements' && y) stamps.reqs[y] = when;
		}
		const del = table(DELETED);
		for (const r of (del && del.rows) || []) if (r[0]) deleted[String(r[0])] = String(r[1] || '');
		const or = (name, from) => { const t = table(name); return t && t.rows.length ? from(t) : {}; };
		return {
			app: 'cpd-tracker', entries: Sheet.entriesFrom(acts), deleted, stamps,
			claims: or(Sheet.CLAIMS, Sheet.claimsFrom), plans: or(Sheet.PLANS, Sheet.plansFrom), settings: or(Sheet.SETTINGS, Sheet.settingsFrom), reqs: or(Sheet.REQUIREMENTS, Sheet.requirementsFrom),
		};
	}

	// ── Remembering which file (browsers keep the permission in IndexedDB, not localStorage) ──
	const openHandles = () => new Promise((ok, no) => { const r = indexedDB.open('cpd-tracker', 1); r.onupgradeneeded = () => r.result.createObjectStore('files'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
	async function store(mode, fn) { const d = await openHandles(); return new Promise((ok, no) => { const t = d.transaction('files', mode), r = fn(t.objectStore('files')); t.oncomplete = () => ok(r && r.result); t.onerror = () => no(t.error); }); }
	const remember = handle => store('readwrite', s => s.put(handle, 'workbook'));
	const recall = () => store('readonly', s => s.get('workbook')).catch(() => null);
	const forget = () => store('readwrite', s => s.delete('workbook')).catch(() => {});

	return { isSupported, TYPE, build, fromData, toBackup, remember, recall, forget };
})();
