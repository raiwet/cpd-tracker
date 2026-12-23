// ═════════════════════════════════════════════
// To and from the Sheet, and reading APEGS's spreadsheet. Nothing here touches the page.
// ═════════════════════════════════════════════
const Sheet = (function () {
	const ACTIVITIES = 'Activities', CLAIMS = 'Claims', PLANS = 'Plans', SETTINGS = 'Settings', REQUIREMENTS = 'Requirements';
	const COLUMNS = [
		['Entry ID', '@'], ['Year', '0'], ['Date', 'yyyy-mm-dd'], ['End date', 'yyyy-mm-dd'], ['Activity', '@'], ['Organizer', '@'], ['Location', '@'], ['Latitude', 'General'], ['Longitude', 'General'], ['Category', '@'], ['Verifiable', '@'],
		['Kind', '@'], ['Hours', 'General'], ['Credits', 'General'], ['Ethics', '@'], ['Verification', '@'], ['Evidence link', '@'], ['Notes', '@'], ['Logged', '@'], ['Updated', '@'],
	];
	const CLAIM_COLUMNS = [['Reporting year', '0'], ['Credits from', '0'], ['Category', '@'], ['Credits', 'General']];
	const PLAN_COLUMNS = [['Year', '0'], ['Job title', '@'], ['Scope of practice', '@'], ['Goals', '@'], ['Planned activities', '@'], ['Updated', '@']];
	const SETTING_COLUMNS = [['Setting', '@'], ['Value', '@']];
	const SETTING_NAMES = { name: 'Name', number: 'Member number', designation: 'Designation', joined: 'Joined APEGS' };
	const REQUIREMENT_COLUMNS = [['Year', '0'], ['Credits', 'General'], ['Verifiable', 'General'], ['Categories', 'General'], ['Ethics', '@'], ['Reason', '@']];

	const row = e => {
		const k = Rules.kind(e.kind), c = Rules.category(e.cat);
		const kindText = Rules.carriedFor(e) ? `Carried over, banked going into ${Rules.carriedFor(e)}` : e.cat === 'technical' && k ? k.name : '';
		return [e.id, Rules.yearOf(e), e.date, e.end || '', e.title, e.org || '', e.location || '', e.lat === undefined ? '' : e.lat, e.lng === undefined ? '' : e.lng, c ? c.name : '', c && c.verifiable ? 'Yes' : 'No', kindText,
			e.hours === '' || e.hours === undefined ? '' : e.hours, Rules.credits(e), e.ethics ? 'Yes' : '', e.verif || '', e.link || '', e.notes || '', e.logged || '', e.updated || ''];
	};

	// A table from the Sheet as objects, by column name
	const KNOWN = [...new Set([COLUMNS, CLAIM_COLUMNS, PLAN_COLUMNS, SETTING_COLUMNS, REQUIREMENT_COLUMNS].flat().map(c => c[0]))];
	function objects(table) {
		if (!table || !table.rows) return [];
		return table.rows.map(r => {
			const o = Object.fromEntries(KNOWN.map(h => [h, '']));  // a column the file doesn't have yet reads as empty
			table.headers.forEach((h, i) => { o[h] = r[i] === null || r[i] === undefined ? '' : String(r[i]); });
			return o;
		});
	}
	const kindFrom = name => { const m = String(name).match(/banked going into (\d{4})/i); return m ? `carried-${m[1]}` : (Rules.KINDS.find(k => k.name === name) || {}).id || ''; };

	// A latitude or longitude, or blank if it isn't one
	const toCoordinate = (v, max) => { const n = Rules.toNumber(v); return n === '' || Math.abs(n) > max ? '' : n; };
	function entriesFrom(table) {
		const entries = {};
		for (const o of objects(table)) {
			const id = o['Entry ID'].trim(), date = o['Date'].slice(0, 10), cat = Rules.catFrom(o['Category']);
			if (!id || !/^\d{4}-\d{2}-\d{2}$/.test(date) || !cat) continue;
			entries[id] = {
				id, date, end: /^\d{4}-\d{2}-\d{2}/.test(o['End date']) ? o['End date'].slice(0, 10) : '', title: o['Activity'], org: o['Organizer'], location: (o['Location'] || '').trim(), lat: toCoordinate(o['Latitude'], 90), lng: toCoordinate(o['Longitude'], 180), cat,
				kind: kindFrom(o['Kind']).startsWith('carried') || cat === 'technical' ? kindFrom(o['Kind']) : '', hours: Rules.toNumber(o['Hours']), credits: Rules.toNumber(o['Credits']),
				ethics: /^(yes|y|true|1|x)$/i.test(o['Ethics'].trim()), verif: o['Verification'], link: (o['Evidence link'] || '').trim(), notes: o['Notes'], logged: o['Logged'], updated: o['Updated'],
			};
		}
		return entries;
	}
	function claimsFrom(table) {
		const claims = {};
		for (const o of objects(table)) {
			const y = Number(o['Reporting year']), fy = Number(o['Credits from']), c = Rules.anyCatFrom(o['Category']), n = Rules.toNumber(o['Credits']);
			if (!y || !fy || !c || !(n > 0)) continue;
			claims[y] = claims[y] || {};
			claims[y][fy] = claims[y][fy] || {};
			claims[y][fy][c] = Rules.round((claims[y][fy][c] || 0) + n);
		}
		return claims;
	}
	const claimRows = claims => {
		const rows = [];
		// Before 2024: the old program's six categories, and the ethics tick as 1
		const named = y => (Rules.isOld(y) ? Rules.OLD_CATS : Rules.CATS).concat([{ id: 'ethics', name: 'Ethics training' }]);
		for (const y of Object.keys(claims).sort()) for (const fy of Object.keys(claims[y]).sort()) for (const c of named(y)) {
			const n = claims[y][fy][c.id];
			if (n > 0) rows.push([Number(y), Number(fy), c.name, n]);
		}
		return rows;
	};
	function plansFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const y = Number(o['Year']);
			// "Scope of practice" was "Area of practice" before 2026-12: older Sheets and files still read
			if (y) out[y] = { job: o['Job title'], area: o['Scope of practice'] || o['Area of practice'] || '', goals: o['Goals'], planned: o['Planned activities'], updated: o['Updated'] };
		}
		return out;
	}
	const planRows = plans => Object.keys(plans).sort().map(y => { const p = plans[y]; return [Number(y), p.job || '', p.area || '', p.goals || '', p.planned || '', p.updated || '']; });
	function settingsFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const k = Object.keys(SETTING_NAMES).find(k => SETTING_NAMES[k] === o['Setting']);
			if (k) out[k] = k === 'joined' ? o['Value'].slice(0, 10) : o['Value'];
		}
		return out;
	}
	const settingRows = s => Object.keys(SETTING_NAMES).map(k => [SETTING_NAMES[k], s[k] || '']);
	function requirementsFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const y = Number(o['Year']);
			if (y) out[y] = { credits: Rules.toNumber(o['Credits']), verifiable: Rules.toNumber(o['Verifiable']), categories: Rules.toNumber(o['Categories']), ethics: !/^(no|n|false|0)$/i.test(o['Ethics'].trim()), reason: o['Reason'] };
		}
		return out;
	}
	const requirementRows = reqs => Object.keys(reqs).sort().map(y => { const r = reqs[y]; return [Number(y), r.credits, r.verifiable, r.categories, r.ethics === false ? 'No' : 'Yes', r.reason || '']; });

	// ── Reading APEGS's Annual Activity Tracker (.xlsx) ──
	// An .xlsx is a zip of XML files; this reads the cells straight from them.

	async function zipFiles(buffer) {
		const view = new DataView(buffer), text = new TextDecoder();
		let at = -1;
		for (let i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 65557); i--) if (view.getUint32(i, true) === 0x06054b50) { at = i; break; }
		if (at < 0) throw new Error('That file doesn\u2019t look like an Excel workbook.');
		const count = view.getUint16(at + 10, true);
		let p = view.getUint32(at + 16, true);
		const files = {};
		for (let i = 0; i < count; i++) {
			if (view.getUint32(p, true) !== 0x02014b50) break;
			const method = view.getUint16(p + 10, true), packed = view.getUint32(p + 20, true), nameLen = view.getUint16(p + 28, true), extra = view.getUint16(p + 30, true), note = view.getUint16(p + 32, true), local = view.getUint32(p + 42, true);
			const name = text.decode(new Uint8Array(buffer, p + 46, nameLen));
			files[name] = async () => {
				const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
				const raw = new Blob([new Uint8Array(buffer, start, packed)]);
				if (method === 0) return raw.text();
				if (!window.DecompressionStream) throw new Error('This browser can\u2019t open Excel files. Try a newer browser, or save it as CSV.');
				return new Response(raw.stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
			};
			p += 46 + nameLen + extra + note;
		}
		return files;
	}
	const xml = s => new DOMParser().parseFromString(s, 'application/xml');
	// Every sheet as { name, cells: { A1: value } }, with formulas' last results
	async function readXlsx(buf) {
		const files = await zipFiles(buf);
		if (!files['xl/workbook.xml']) throw new Error('That file doesn\u2019t look like an Excel workbook.');
		const shared = files['xl/sharedStrings.xml'] ? [...xml(await files['xl/sharedStrings.xml']()).getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
		const rels = {};
		if (files['xl/_rels/workbook.xml.rels']) for (const r of xml(await files['xl/_rels/workbook.xml.rels']()).getElementsByTagName('Relationship')) rels[r.getAttribute('Id')] = r.getAttribute('Target');
		const sheets = [];
		for (const s of xml(await files['xl/workbook.xml']()).getElementsByTagName('sheet')) {
			const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
			let target = rels[rid] || '';
			target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
			if (!files[target]) continue;
			const cells = {};
			for (const c of xml(await files[target]()).getElementsByTagName('c')) {
				const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
				let val = '';
				if (t === 's' && v) val = shared[Number(v.textContent)] || '';
				else if (t === 'inlineStr') val = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
				else if (v) val = t === 'str' || t === 'e' || t === 'b' ? v.textContent : Number(v.textContent);
				if (val !== '' && val !== null) cells[c.getAttribute('r')] = val;
			}
			sheets.push({ name: s.getAttribute('name'), cells });
		}
		return sheets;
	}

	// A date from a cell: an Excel day number, or text like 2024-03-14, 3/14/2024 or March 14, 2024
	function toDate(v, year) {
		if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
		const s = String(v || '').trim();
		let m = s.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
		if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
		m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);  // month/day/year, as Excel in North America
		if (m) return `${m[3].length === 2 ? '20' + m[3] : m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
		if (s) { const d = new Date(s + (/\d{4}/.test(s) ? '' : ' ' + year)); if (!isNaN(d)) return d.toISOString().slice(0, 10); }
		return '';
	}

	// What's in one APEGS tracker: activities from each year's tab, claims from the Summary tab,
	// and credits banked from years before the file (which become an opening entry for that year)
	function fromTracker(sheets) {
		const log = { entries: [], claims: {}, opening: [], settings: {}, years: new Set(), undated: 0 };
		const col = (ref) => ref.replace(/\d+/g, ''), rowOf = ref => Number(ref.replace(/[A-Z]+/g, ''));
		for (const sheet of sheets) {
			const c = sheet.cells, rows = {};
			for (const ref of Object.keys(c)) { const r = rowOf(ref); (rows[r] = rows[r] || {})[col(ref)] = c[ref]; }
			const year = Number(String(sheet.name).match(/^\s*(\d{4})\s*$/) ? sheet.name.trim() : c.B7);
			if (/^\d{4}$/.test(String(year)) && year > 1990 && /annual activity record/i.test(String(c.A2 || c.A1 || '')) || /^\d{4}$/.test(String(sheet.name).trim())) {
				if (!(year > 1990)) continue;
				if (c.B5 && !log.settings.name) log.settings.name = String(c.B5).trim();
				if (c.B6 && !log.settings.number) log.settings.number = String(c.B6).trim();
				let current = '', ethics = false;
				for (const rowNumber of Object.keys(rows).map(Number).sort((a, b) => a - b)) {
					const a = String(rows[rowNumber].A ?? '').trim();
					if (/^credit summary/i.test(a)) break;
					const found = Rules.catFrom(a.split('\n')[0]);
					if (/^ethics activity/i.test(a)) { current = 'formal'; ethics = true; continue; }
					if (found && (/\(|see section|^formal activity|^presenting|^technical|^informal activity|^participation/i.test(a)) && !rows[rowNumber].D && !rows[rowNumber].E) { current = found; ethics = false; continue; }
					if (!current || !a || /^completed activity|^verifiable activity|^non-verifiable/i.test(a)) continue;
					const hours = Rules.toNumber(rows[rowNumber].D), credits = Rules.toNumber(rows[rowNumber].E);
					if (!(hours > 0) && !(credits > 0)) continue;
					let date = toDate(rows[rowNumber].C, year), note = '';
					if (!date || Number(date.slice(0, 4)) !== year) { note = rows[rowNumber].C ? `Date in APEGS tracker: ${rows[rowNumber].C}` : 'No date in the APEGS tracker.'; date = `${year}-12-31`; log.undated++; }
					log.entries.push({ date, title: a, org: String(rows[rowNumber].B ?? '').trim(), cat: current, kind: '', hours: current === 'technical' ? '' : (hours || credits), credits: credits || hours, ethics: ethics && current === 'formal', verif: '', notes: note });
					log.years.add(year);
				}
			}
			if (/summary/i.test(sheet.name)) {
				const rowNumbers = Object.keys(rows).map(Number).sort((a, b) => a - b);
				// Credits used each reporting year, by the year they're from
				for (const r of rowNumbers) {
					const m = String(rows[r].A ?? '').match(/reporting year\s*=\s*(\d{4})/i);
					if (!m) continue;
					const ry = Number(m[1]);
					for (let k = r + 1; k <= r + 8; k++) {
						const cid = Rules.catFrom(String(rows[k] && rows[k].A || ''));
						if (!cid || !rows[k]) continue;
						for (const [yc, nc] of [['E', 'F'], ['H', 'I'], ['K', 'L']]) {
							const fy = Number(rows[k][yc]), n = Rules.toNumber(rows[k][nc]);
							if (fy && n > 0) { log.claims[ry] = log.claims[ry] || {}; log.claims[ry][fy] = log.claims[ry][fy] || {}; log.claims[ry][fy][cid] = Rules.round((log.claims[ry][fy][cid] || 0) + n); }
						}
					}
				}
				// Banked credits from before the tracker, still banked going into its first reporting year
				const firstReport = Math.min(...rowNumbers.map(r => (String(rows[r].A ?? '').match(/reporting year\s*=\s*(\d{4})/i) || [])[1]).filter(Boolean).map(Number));
				for (const r of rowNumbers) {
					if (!/^banked credits from previous/i.test(String(rows[r].A ?? ''))) continue;
					const head = rows[r + 1] || {}, years = {};
					for (const k of ['B', 'C', 'D']) { const m = String(head[k] ?? '').match(/(\d{4})/); if (m) years[k] = Number(m[1]); }
					for (let k = r + 2; k <= r + 9; k++) {
						const cid = Rules.catFrom(String(rows[k] && rows[k].A || ''));
						if (!cid || /activity categories/i.test(String(rows[k].A))) continue;
						for (const [colName, y] of Object.entries(years)) { const n = Rules.toNumber(rows[k][colName]); if (n > 0) log.opening.push({ year: y, cat: cid, credits: n, into: Number.isFinite(firstReport) ? firstReport : y + 1 }); }
					}
				}
			}
		}
		return log;
	}

	return { ACTIVITIES, CLAIMS, PLANS, SETTINGS, REQUIREMENTS, COLUMNS, CLAIM_COLUMNS, PLAN_COLUMNS, SETTING_COLUMNS, REQUIREMENT_COLUMNS, row, entriesFrom, claimsFrom, claimRows, plansFrom, planRows, settingsFrom, settingRows, requirementsFrom, requirementRows, readXlsx, fromTracker, toDate, kindFrom };
})();
