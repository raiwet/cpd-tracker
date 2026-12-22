// ═════════════════════════════════════════════
// To and from the Sheet, and reading APEGS's spreadsheet. Nothing here touches the page.
// ═════════════════════════════════════════════
const S = (function () {
	const ACTIVITIES = 'Activities', CLAIMS = 'Claims', PLANS = 'Plans', SETTINGS = 'Settings', REQUIREMENTS = 'Requirements';
	const COLUMNS = [
		['Entry ID', '@'], ['Year', '0'], ['Date', 'yyyy-mm-dd'], ['End date', 'yyyy-mm-dd'], ['Activity', '@'], ['Organizer', '@'], ['Location', '@'], ['Latitude', 'General'], ['Longitude', 'General'], ['Category', '@'], ['Verifiable', '@'],
		['Kind', '@'], ['Hours', 'General'], ['Credits', 'General'], ['Ethics', '@'], ['Verification', '@'], ['Evidence link', '@'], ['Notes', '@'], ['Logged', '@'], ['Updated', '@'],
	];
	const CLAIM_COLUMNS = [['Reporting year', '0'], ['Credits from', '0'], ['Category', '@'], ['Credits', 'General']];
	const PLAN_COLUMNS = [['Year', '0'], ['Job title', '@'], ['Scope of practice', '@'], ['Goals', '@'], ['Planned activities', '@'], ['Updated', '@']];
	const SETTING_COLUMNS = [['Setting', '@'], ['Value', '@']];
	const SETTING_NAMES = { name: 'Name', number: 'Member number', designation: 'Designation', joined: 'Joined APEGS' };
	const REQ_COLUMNS = [['Year', '0'], ['Credits', 'General'], ['Verifiable', 'General'], ['Categories', 'General'], ['Ethics', '@'], ['Reason', '@']];

	const row = e => {
		const k = R.kind(e.kind), c = R.cat(e.cat);
		const kindText = R.carriedFor(e) ? `Carried over, banked going into ${R.carriedFor(e)}` : e.cat === 'technical' && k ? k.name : '';
		return [e.id, R.yearOf(e), e.date, e.end || '', e.title, e.org || '', e.location || '', e.lat === undefined ? '' : e.lat, e.lng === undefined ? '' : e.lng, c ? c.name : '', c && c.verifiable ? 'Yes' : 'No', kindText,
			e.hours === '' || e.hours === undefined ? '' : e.hours, R.credits(e), e.ethics ? 'Yes' : '', e.verif || '', e.link || '', e.notes || '', e.logged || '', e.updated || ''];
	};

	// A table from the Sheet as objects, by column name
	const KNOWN = [...new Set([COLUMNS, CLAIM_COLUMNS, PLAN_COLUMNS, SETTING_COLUMNS, REQ_COLUMNS].flat().map(c => c[0]))];
	function objects(table) {
		if (!table || !table.rows) return [];
		return table.rows.map(r => {
			const o = Object.fromEntries(KNOWN.map(h => [h, '']));  // a column the file doesn't have yet reads as empty
			table.headers.forEach((h, i) => { o[h] = r[i] === null || r[i] === undefined ? '' : String(r[i]); });
			return o;
		});
	}
	const kindFrom = name => { const m = String(name).match(/banked going into (\d{4})/i); return m ? `carried-${m[1]}` : (R.KINDS.find(k => k.name === name) || {}).id || ''; };

	// A latitude or longitude, or blank if it isn't one
	const coord = (v, max) => { const n = R.num(v); return n === '' || Math.abs(n) > max ? '' : n; };
	function entriesFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const id = o['Entry ID'].trim(), date = o['Date'].slice(0, 10), cat = R.catFrom(o['Category']);
			if (!id || !/^\d{4}-\d{2}-\d{2}$/.test(date) || !cat) continue;
			out[id] = {
				id, date, end: /^\d{4}-\d{2}-\d{2}/.test(o['End date']) ? o['End date'].slice(0, 10) : '', title: o['Activity'], org: o['Organizer'], location: (o['Location'] || '').trim(), lat: coord(o['Latitude'], 90), lng: coord(o['Longitude'], 180), cat,
				kind: kindFrom(o['Kind']).startsWith('carried') || cat === 'technical' ? kindFrom(o['Kind']) : '', hours: R.num(o['Hours']), credits: R.num(o['Credits']),
				ethics: /^(yes|y|true|1|x)$/i.test(o['Ethics'].trim()), verif: o['Verification'], link: (o['Evidence link'] || '').trim(), notes: o['Notes'], logged: o['Logged'], updated: o['Updated'],
			};
		}
		return out;
	}
	function claimsFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const y = Number(o['Reporting year']), fy = Number(o['Credits from']), c = R.anyCatFrom(o['Category']), n = R.num(o['Credits']);
			if (!y || !fy || !c || !(n > 0)) continue;
			out[y] = out[y] || {};
			out[y][fy] = out[y][fy] || {};
			out[y][fy][c] = R.round((out[y][fy][c] || 0) + n);
		}
		return out;
	}
	const claimRows = claims => {
		const rows = [];
		// Before 2024: the old program's six categories, and the ethics tick as 1
		const named = y => (R.isOld(y) ? R.OLD_CATS : R.CATS).concat([{ id: 'ethics', name: 'Ethics training' }]);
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
	function reqsFrom(table) {
		const out = {};
		for (const o of objects(table)) {
			const y = Number(o['Year']);
			if (y) out[y] = { credits: R.num(o['Credits']), verifiable: R.num(o['Verifiable']), categories: R.num(o['Categories']), ethics: !/^(no|n|false|0)$/i.test(o['Ethics'].trim()), reason: o['Reason'] };
		}
		return out;
	}
	const reqRows = reqs => Object.keys(reqs).sort().map(y => { const r = reqs[y]; return [Number(y), r.credits, r.verifiable, r.categories, r.ethics === false ? 'No' : 'Yes', r.reason || '']; });

	// ── Reading APEGS's Annual Activity Tracker (.xlsx) ──
	// An .xlsx is a zip of XML files; this reads the cells straight from them.

	async function zipFiles(buf) {
		const v = new DataView(buf), text = new TextDecoder();
		let at = -1;
		for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 65557); i--) if (v.getUint32(i, true) === 0x06054b50) { at = i; break; }
		if (at < 0) throw new Error('That file doesn\u2019t look like an Excel workbook.');
		const count = v.getUint16(at + 10, true);
		let p = v.getUint32(at + 16, true);
		const files = {};
		for (let i = 0; i < count; i++) {
			if (v.getUint32(p, true) !== 0x02014b50) break;
			const method = v.getUint16(p + 10, true), packed = v.getUint32(p + 20, true), nameLen = v.getUint16(p + 28, true), extra = v.getUint16(p + 30, true), note = v.getUint16(p + 32, true), local = v.getUint32(p + 42, true);
			const name = text.decode(new Uint8Array(buf, p + 46, nameLen));
			files[name] = async () => {
				const start = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
				const raw = new Blob([new Uint8Array(buf, start, packed)]);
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
		const f = await zipFiles(buf);
		if (!f['xl/workbook.xml']) throw new Error('That file doesn\u2019t look like an Excel workbook.');
		const shared = f['xl/sharedStrings.xml'] ? [...xml(await f['xl/sharedStrings.xml']()).getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
		const rels = {};
		if (f['xl/_rels/workbook.xml.rels']) for (const r of xml(await f['xl/_rels/workbook.xml.rels']()).getElementsByTagName('Relationship')) rels[r.getAttribute('Id')] = r.getAttribute('Target');
		const sheets = [];
		for (const s of xml(await f['xl/workbook.xml']()).getElementsByTagName('sheet')) {
			const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
			let target = rels[rid] || '';
			target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
			if (!f[target]) continue;
			const cells = {};
			for (const c of xml(await f[target]()).getElementsByTagName('c')) {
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
		const out = { entries: [], claims: {}, opening: [], settings: {}, years: new Set(), undated: 0 };
		const col = (ref) => ref.replace(/\d+/g, ''), rowOf = ref => Number(ref.replace(/[A-Z]+/g, ''));
		for (const sh of sheets) {
			const c = sh.cells, rows = {};
			for (const ref of Object.keys(c)) { const r = rowOf(ref); (rows[r] = rows[r] || {})[col(ref)] = c[ref]; }
			const year = Number(String(sh.name).match(/^\s*(\d{4})\s*$/) ? sh.name.trim() : c.B7);
			if (/^\d{4}$/.test(String(year)) && year > 1990 && /annual activity record/i.test(String(c.A2 || c.A1 || '')) || /^\d{4}$/.test(String(sh.name).trim())) {
				if (!(year > 1990)) continue;
				if (c.B5 && !out.settings.name) out.settings.name = String(c.B5).trim();
				if (c.B6 && !out.settings.number) out.settings.number = String(c.B6).trim();
				let current = '', ethics = false;
				for (const r of Object.keys(rows).map(Number).sort((a, b) => a - b)) {
					const a = String(rows[r].A ?? '').trim();
					if (/^credit summary/i.test(a)) break;
					const found = R.catFrom(a.split('\n')[0]);
					if (/^ethics activity/i.test(a)) { current = 'formal'; ethics = true; continue; }
					if (found && (/\(|see section|^formal activity|^presenting|^technical|^informal activity|^participation/i.test(a)) && !rows[r].D && !rows[r].E) { current = found; ethics = false; continue; }
					if (!current || !a || /^completed activity|^verifiable activity|^non-verifiable/i.test(a)) continue;
					const hours = R.num(rows[r].D), credits = R.num(rows[r].E);
					if (!(hours > 0) && !(credits > 0)) continue;
					let date = toDate(rows[r].C, year), note = '';
					if (!date || Number(date.slice(0, 4)) !== year) { note = rows[r].C ? `Date in APEGS tracker: ${rows[r].C}` : 'No date in the APEGS tracker.'; date = `${year}-12-31`; out.undated++; }
					out.entries.push({ date, title: a, org: String(rows[r].B ?? '').trim(), cat: current, kind: '', hours: current === 'technical' ? '' : (hours || credits), credits: credits || hours, ethics: ethics && current === 'formal', verif: '', notes: note });
					out.years.add(year);
				}
			}
			if (/summary/i.test(sh.name)) {
				const all = Object.keys(rows).map(Number).sort((a, b) => a - b);
				// Credits used each reporting year, by the year they're from
				for (const r of all) {
					const m = String(rows[r].A ?? '').match(/reporting year\s*=\s*(\d{4})/i);
					if (!m) continue;
					const ry = Number(m[1]);
					for (let k = r + 1; k <= r + 8; k++) {
						const cid = R.catFrom(String(rows[k] && rows[k].A || ''));
						if (!cid || !rows[k]) continue;
						for (const [yc, nc] of [['E', 'F'], ['H', 'I'], ['K', 'L']]) {
							const fy = Number(rows[k][yc]), n = R.num(rows[k][nc]);
							if (fy && n > 0) { out.claims[ry] = out.claims[ry] || {}; out.claims[ry][fy] = out.claims[ry][fy] || {}; out.claims[ry][fy][cid] = R.round((out.claims[ry][fy][cid] || 0) + n); }
						}
					}
				}
				// Banked credits from before the tracker, still banked going into its first reporting year
				const firstReport = Math.min(...all.map(r => (String(rows[r].A ?? '').match(/reporting year\s*=\s*(\d{4})/i) || [])[1]).filter(Boolean).map(Number));
				for (const r of all) {
					if (!/^banked credits from previous/i.test(String(rows[r].A ?? ''))) continue;
					const head = rows[r + 1] || {}, years = {};
					for (const k of ['B', 'C', 'D']) { const m = String(head[k] ?? '').match(/(\d{4})/); if (m) years[k] = Number(m[1]); }
					for (let k = r + 2; k <= r + 9; k++) {
						const cid = R.catFrom(String(rows[k] && rows[k].A || ''));
						if (!cid || /activity categories/i.test(String(rows[k].A))) continue;
						for (const [colName, y] of Object.entries(years)) { const n = R.num(rows[k][colName]); if (n > 0) out.opening.push({ year: y, cat: cid, credits: n, into: Number.isFinite(firstReport) ? firstReport : y + 1 }); }
					}
				}
			}
		}
		return out;
	}

	return { ACTIVITIES, CLAIMS, PLANS, SETTINGS, REQUIREMENTS, COLUMNS, CLAIM_COLUMNS, PLAN_COLUMNS, SETTING_COLUMNS, REQ_COLUMNS, row, entriesFrom, claimsFrom, claimRows, plansFrom, planRows, settingsFrom, settingRows, reqsFrom, reqRows, readXlsx, fromTracker, toDate, kindFrom };
})();
