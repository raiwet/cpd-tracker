(function () {
	const $ = id => document.getElementById(id);
	const STORE = 'cpd-tracker', SHEET = 'cpd-sheet';
	const today = () => new Date().toLocaleDateString('en-CA');
	const thisYear = () => Number(today().slice(0, 4));
	const niceDate = d => new Date(d + 'T12:00').toLocaleDateString('en-CA', { month: 'short', day: 'numeric', year: 'numeric' });
	const uuid = () => crypto.randomUUID ? crypto.randomUUID() : [...crypto.getRandomValues(new Uint8Array(16))].map(b => b.toString(16).padStart(2, '0')).join('');
	const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids.filter(k => k !== null && k !== undefined && k !== false)); return e; };
	const fit = box => { box.style.height = 'auto'; box.style.height = box.scrollHeight + 4 + 'px'; };
	const fmt = R.fmt, plural = (n, one, many) => `${fmt(n)} ${Number(n) === 1 ? one : many}`;
	const isLink = s => /^https?:\/\/\S+$/i.test(String(s).trim());

	// ── What's kept on this device ───────────────

	let D;
	try { D = JSON.parse(localStorage.getItem(STORE)); } catch (e) {}
	D = Object.assign({ entries: {}, claims: {}, plans: {}, settings: {}, reqs: {}, queue: [], lastSync: 0 }, D || {});
	// What's saved has a version. When its shape changes, raise DATA_VERSION and upgrade older
	// data here, one version at a time (if (D.v < 2) { …; D.v = 2; }), so nothing saved is lost.
	const DATA_VERSION = 1;
	if (!(D.v >= 1)) D.v = 1;  // saved before versions were added
	if (D.v > DATA_VERSION) console.warn('Saved by a newer version of this tool; it may not all show here.');
	// When settings, each year's claim and requirements last changed, and activities deleted:
	// a full backup carries these, so the newer of two computers' versions wins
	D.stamps = Object.assign({ settings: '', claims: {}, reqs: {} }, D.stamps || {});
	D.deleted = D.deleted || {};
	const stamp = (kind, y) => { const now = new Date().toISOString(); if (y === undefined) D.stamps[kind] = now; else D.stamps[kind][y] = now; };
	let C = { url: '', key: '' };
	try { C = Object.assign(C, JSON.parse(localStorage.getItem(SHEET))); } catch (e) {}
	const keep = () => { try { localStorage.setItem(STORE, JSON.stringify(D)); return true; } catch (e) { say('This device is out of room, so this wasn\u2019t saved.'); return false; } };
	const keepSheet = () => { try { localStorage.setItem(SHEET, JSON.stringify(C)); } catch (e) {} };
	// Activities save one by one; claims, plans, settings and requirements are each saved as a whole
	function queue(op, later) {
		D.queue = D.queue.filter(o => op.id ? o.id !== op.id : o.type !== op.type);
		D.queue.push(op);
		if (!later) keep();
	}
	const list = () => Object.values(D.entries).sort((a, b) => b.date.localeCompare(a.date) || (b.updated || '').localeCompare(a.updated || ''));

	// ── Syncing with the Sheet ───────────────────

	let syncing = false, again = false, problem = '';
	const connected = () => !!(C.url && C.key);
	const cols = c => c.map(x => x[0]), formats = c => c.map(x => x[1]);
	function toSheet(op) {
		if (op.type === 'save') return D.entries[op.id] && { action: 'save', table: S.ACTIVITIES, headers: cols(S.COLUMNS), formats: formats(S.COLUMNS), rows: [S.row(D.entries[op.id])] };
		if (op.type === 'delete') return { action: 'delete', table: S.ACTIVITIES, id: 'Entry ID', ids: [op.id] };
		if (op.type === 'claims') return { action: 'replace', table: S.CLAIMS, headers: cols(S.CLAIM_COLUMNS), formats: formats(S.CLAIM_COLUMNS), rows: S.claimRows(D.claims) };
		if (op.type === 'plans') return { action: 'replace', table: S.PLANS, headers: cols(S.PLAN_COLUMNS), formats: formats(S.PLAN_COLUMNS), rows: S.planRows(D.plans) };
		if (op.type === 'settings') return { action: 'replace', table: S.SETTINGS, headers: cols(S.SETTING_COLUMNS), formats: formats(S.SETTING_COLUMNS), rows: S.settingRows(D.settings) };
		if (op.type === 'reqs') return { action: 'replace', table: S.REQUIREMENTS, headers: cols(S.REQ_COLUMNS), formats: formats(S.REQ_COLUMNS), rows: S.reqRows(D.reqs) };
	}

	// Tells apart being offline from the Sheet not answering (a wrong address, or not shared with Anyone)
	const reach = (url, options) => fetch(url, options).catch(() => { throw new Error(navigator.onLine ? 'unreachable' : 'offline'); });
	async function sync() {
		if (fileMode()) return saveFile();
		if (!connected()) return showSync();
		if (syncing) { again = true; return; }
		syncing = true;
		problem = '';
		showSync();
		const sent = D.queue.slice();
		try {
			// Every save goes in one batch, so a big import is one quick request
			const ops = sent.map(toSheet).filter(Boolean), saves = ops.filter(o => o.action === 'save');
			const batch = saves.length ? [Object.assign({}, saves[0], { rows: saves.flatMap(o => o.rows) })] : [];
			const tables = [S.ACTIVITIES, S.CLAIMS, S.PLANS, S.SETTINGS, S.REQUIREMENTS];
			const answer = await reach(C.url, { method: 'POST', body: JSON.stringify({ key: C.key, ops: batch.concat(ops.filter(o => o.action !== 'save')), pull: tables }) }).then(r => r.json());
			if (!answer.ok) throw new Error(answer.error === 'key' ? 'key' : 'sheet: ' + answer.error);
			D.queue = D.queue.filter(op => !sent.includes(op));
			const t = answer.tables, waiting = type => D.queue.some(op => op.type === type);
			const fresh = S.entriesFrom(t[S.ACTIVITIES]);
			for (const op of D.queue) {
				if (op.type === 'save' && D.entries[op.id]) fresh[op.id] = D.entries[op.id];
				if (op.type === 'delete') delete fresh[op.id];
			}
			// After saving to an Excel file, or a new connection: anything newer here goes up, nothing is lost
			const merging = D.mergeNext;
			if (merging) {
				for (const e of Object.values(D.entries)) if (!fresh[e.id] || (e.updated || '') > (fresh[e.id].updated || '')) { fresh[e.id] = e; queue({ type: 'save', id: e.id }, true); again = true; }
				for (const [id, when] of Object.entries(D.deleted)) if (fresh[id] && when > (fresh[id].updated || '')) { delete fresh[id]; queue({ type: 'delete', id }, true); again = true; }
			}
			D.entries = fresh;
			// A new Sheet gets what's on this device; otherwise the Sheet's copy wins
			const take = (type, table, from, key) => {
				const got = t[table] && t[table].rows && t[table].rows.length ? from(t[table]) : null;
				if (waiting(type)) return;
				if (got && merging) {
					const mine = D[key];
					let more = false;
					for (const [k, v] of Object.entries(mine)) {
						const newer = key === 'plans' ? !got[k] || (v.updated || '') > (got[k].updated || '') : key === 'settings' ? !got[k] && v : !(k in got);
						if (newer) { got[k] = v; more = true; }
					}
					if (more) { queue({ type }, true); again = true; }
				}
				if (got) D[key] = got;
				else if (Object.keys(D[key]).length) { queue({ type }, true); again = true; }
			};
			take('claims', S.CLAIMS, S.claimsFrom, 'claims');
			take('plans', S.PLANS, S.plansFrom, 'plans');
			take('settings', S.SETTINGS, S.settingsFrom, 'settings');
			take('reqs', S.REQUIREMENTS, S.reqsFrom, 'reqs');
			D.lastSync = Date.now();
			D.mergeNext = false;
			keep();
			renderAll();
		} catch (err) {
			problem = err instanceof SyntaxError ? 'not data' : err.message || 'something went wrong';  // SyntaxError: a web page came back, not data
			if (!['key', 'offline', 'unreachable', 'not data'].includes(problem)) console.error(err);
		} finally {
			syncing = false;
			showSync();
			if (again) { again = false; sync(); }
		}
	}

	function showSync() {
		if (window.Safety) Safety.report({ connected: connected() || (fileMode() && !!fileHandle && fileState === 'saved'), waiting: fileMode() ? 0 : D.queue.length, problem: fileMode() ? '' : problem, retry: sync });  // warns at the top if changes are stuck
		const waiting = D.queue.length, changes = waiting === 1 ? '1 change' : `${waiting} changes`;
		let text;
		$('file-allow').hidden = !(fileMode() && fileState === 'allow');
		if (fileMode()) {
			const name = fileHandle ? fileHandle.name : '';
			text = !X.can() ? 'Saving to a file needs Chrome or Edge on a computer. Saved on this device only.'
				: !fileHandle ? 'Saved on this device only. Pick the Excel file to save to in Settings.'
				: fileState === 'allow' ? `To keep saving to ${name}, tap Allow.`
				: fileState === 'saving' ? 'Saving…'
				: fileState === 'failed' ? `Couldn\u2019t save to ${name}. If it\u2019s open in Excel, close it; it\u2019ll try again.`
				: fileState === 'other' ? `${name} isn\u2019t a file this tracker saved, so it was left alone. Pick another in Settings.`
				: `Saved to ${name}.`;
			$('sync').textContent = text;
			showFile();
			showNudge();
			return;
		}
		if (!connected()) text = 'Saved on this device only. Turn on sync in Settings.';
		else if (syncing) text = 'Syncing…';
		else if (problem === 'key') text = 'Not syncing: the key is wrong. Check it in Settings.';
		else if (problem === 'not data') text = 'Not syncing: the address sent back a web page, not data. Check that it ends in /exec and the script is deployed with access for Anyone.';
		else if (problem === 'unreachable') text = 'Couldn\u2019t sync. Check the address in Settings, and that the script is deployed with access for Anyone.';
		else if (problem === 'offline') text = waiting ? `Offline. ${changes} will sync when you're back online.` : 'Offline. Showing what\u2019s on this device.';
		else if (problem) text = `Couldn't sync: ${problem}.`;
		else text = waiting ? `${changes} waiting to sync.` : 'Synced.';
		$('sync').textContent = text;
		showNudge();
	}

	// ── Saving to an Excel file on this computer ─
	// The file is written after every change and read back (and merged) when the tracker opens.
	// The browser asks once per visit before a page may change a file, so you may need to tap Allow.

	let fileHandle = null, fileState = '', fileSaving = false, fileAgain = false, fileSeen = null;  // fileSeen: when the file last changed, as we last read or wrote it
	D.store = D.store || 'sheet';
	const fileMode = () => D.store === 'file';
	async function permitted(ask) {
		if (!fileHandle) return false;
		const how = { mode: 'readwrite' };
		try {
			if (await fileHandle.queryPermission(how) === 'granted') return true;
			return ask && await fileHandle.requestPermission(how) === 'granted';
		} catch (e) { return false; }
	}
	async function saveFile() {
		if (!fileHandle) return showSync();
		if (fileSaving) { fileAgain = true; return; }
		if (!(await permitted(false))) { fileState = 'allow'; return showSync(); }
		fileSaving = true;
		fileState = 'saving';
		showSync();
		try {
			// Changed since we last saw it (another computer, or a copy put back): bring that in first
			const f = await fileHandle.getFile();
			if (f.size && f.lastModified !== fileSeen && await readFile() === 'other') { fileState = 'other'; return; }
			const w = await fileHandle.createWritable();
			await w.write(X.fromData(D));
			await w.close();
			fileSeen = (await fileHandle.getFile()).lastModified;
			D.queue = [];
			keep();
			fileState = 'saved';
		} catch (err) {
			fileState = 'failed';
			setTimeout(() => { if (fileMode() && fileState === 'failed') saveFile(); }, 30000);  // try again, in case it was open in Excel
		} finally {
			fileSaving = false;
			showSync();
			if (fileAgain) { fileAgain = false; saveFile(); }
		}
	}
	// What's in the file, merged in: the newer of each thing wins. 'other' if it's not a CPD Tracker file.
	async function readFile() {
		const f = await fileHandle.getFile();
		if (!f.size) return '';
		let b = null;
		try { b = X.toBackup(await S.readXlsx(await f.arrayBuffer())); } catch (e) {}
		if (!b) return 'other';
		fileSeen = f.lastModified;
		const m = planMerge(b), text = mergeText(m);
		if (text) { applyMerge(m); keep(); renderAll(); say(`Brought in from ${f.name}: ${text}.`); }
		return text;
	}
	async function startFile() {
		if (!X.can()) return showSync();
		try { fileHandle = await X.recall(); } catch (e) { fileHandle = null; }
		if (!fileHandle) return showSync();
		if (await permitted(false)) { await readFile().catch(() => {}); saveFile(); } else { fileState = 'allow'; showSync(); }
	}
	$('file-allow').addEventListener('click', async () => {
		if (!(await permitted(true))) return;
		await readFile().catch(() => {});
		saveFile();
	});
	async function useFile(handle, existing) {
		fileHandle = handle;
		fileSeen = null;
		if (!(await permitted(true))) { fileState = 'allow'; showFile('The browser didn\u2019t allow changing that file.'); return showSync(); }
		// Always read it first: a tracker file you saved over keeps everything in it
		let got;
		try { got = await readFile(); } catch (e) { got = 'other'; }
		if (got === 'other') {
			if (existing) { fileHandle = null; showFile('That isn\u2019t a file this tracker saved. Pick one it made, or make a new one.'); return showSync(); }
			try { fileSeen = (await handle.getFile()).lastModified; } catch (e) {}  // you chose to replace it
		}
		await X.remember(handle);
		D.store = 'file';
		keep();
		await saveFile();
		showFile(`Saving to ${handle.name}.`);
	}
	const xlsxType = [{ description: 'Excel workbook', accept: { [X.TYPE]: ['.xlsx'] } }];
	$('file-new').addEventListener('click', async () => {
		let h;
		try { h = await showSaveFilePicker({ suggestedName: 'cpd-tracker.xlsx', types: xlsxType }); } catch (e) { return; }  // cancelled
		useFile(h, false);
	});
	$('file-open').addEventListener('click', async () => {
		let h;
		try { [h] = await showOpenFilePicker({ types: xlsxType }); } catch (e) { return; }
		useFile(h, true);
	});
	document.querySelectorAll('[name=store]').forEach(r => r.addEventListener('change', () => {
		if (D.store === 'file' && r.value === 'sheet') D.mergeNext = true;
		D.store = r.value;
		keep();
		showFile();
		if (fileMode()) startFile(); else { fileState = ''; sync(); }
		showSync();
	}));
	function showFile(message) {
		document.querySelectorAll('[name=store]').forEach(r => { r.checked = r.value === D.store; });
		$('file-box').hidden = !fileMode();
		$('sheet-box').hidden = fileMode();
		const ok = fileMode() && fileHandle && fileState === 'saved';
		$('file-state').className = 'sheet-state' + (ok ? ' on' : '');
		$('file-state-text').textContent = !X.can() ? 'Needs Chrome or Edge on a computer' : fileHandle ? (ok ? `Saving to ${fileHandle.name}` : fileHandle.name) : 'No file chosen';
		$('file-new').disabled = $('file-open').disabled = !X.can();
		if (message !== undefined) $('file-status').textContent = message;
	}

	// ── Working out each year ────────────────────

	const firstYear = () => {
		const ys = Object.values(D.entries).map(R.yearOf).concat(Object.keys(D.claims).map(Number));
		const joined = /^\d{4}/.test(D.settings.joined || '') ? Number(D.settings.joined.slice(0, 4)) : 0;
		return Math.min(joined || thisYear(), ...ys, thisYear());
	};
	const lastYear = () => Math.max(thisYear(), ...Object.values(D.entries).map(R.yearOf));
	const ledger = () => R.ledger(Object.values(D.entries), D.settings, D.reqs, D.claims, lastYear());

	// ── Views ────────────────────────────────────

	const view = () => document.querySelector('[name=view]:checked').value;
	function showView() {
		for (const v of ['log', 'history', 'years']) $('view-' + v).hidden = view() !== v;
		renderAll();
	}
	function go(v) { document.querySelector(`[name=view][value=${v}]`).checked = true; showView(); }
	document.querySelectorAll('[name=view]').forEach(r => r.addEventListener('change', () => { backTo = null; if (!editing) $('cancel').hidden = true; showClear(); showView(); }));  // tapping a tab yourself: no going back afterwards

	// One year for the whole page: the summary beside Log, Activities and Years all show it
	let showYear = thisYear();
	function renderYearSelect() {
		const all = ledger(), first = firstYear(), last = lastYear();
		if (showYear < first || showYear > last) showYear = thisYear();
		const done = y => { const L = all[y]; return L && L.req.member && Object.values(L.met).every(Boolean); };
		$('year').replaceChildren(...Array.from({ length: last - first + 1 }, (_, i) => last - i).map(y => el('option', { value: y, textContent: y + (done(y) ? ' \u2713' : ''), selected: y === showYear })));
	}
	try { const y = Number(sessionStorage.getItem('cpd-year')); if (y) showYear = y; } catch (e) {}  // the year, after a refresh (remember.js does the tab)
	function pickYear(y) { try { sessionStorage.setItem('cpd-year', y); } catch (e) {} showYear = y; claimDraft = null; editingPlan = false; allYears = false; count = 50; renderAll(); }
	$('year').addEventListener('change', () => pickYear(Number($('year').value)));

	// ── Log an activity ──────────────────────────

	let editing = null;
	// Messages pop up at the bottom for a few seconds, longer if there's more to read; a deletion offers Undo.
	let toastTimer;
	function say(text, undo) {
		if (!text) return;  // nothing to say: let any message finish on its own
		const t = $('toast');
		clearTimeout(toastTimer);
		$('toast-text').textContent = text;
		$('toast-undo').hidden = !undo;
		t.classList.toggle('danger', !!undo);  // a deletion: red, with Undo
		$('toast-undo').onclick = () => { hide(); undo(); };
		// An open pop-up blocks taps outside it, so the toast goes inside the top one (or back under the page)
		const host = [...document.querySelectorAll('dialog[open]')].pop() || $('toast-home');
		if (t.parentElement !== host) { t.classList.remove('show'); host.append(t); }
		requestAnimationFrame(() => requestAnimationFrame(() => t.classList.add('show')));
		const hide = () => t.classList.remove('show');
		toastTimer = setTimeout(hide, Math.min(8000, (undo ? 6000 : 3000) + text.length * 30));
	}
	const catNow = () => (document.querySelector('[name=cat]:checked') || {}).value || '';

	$('cats').replaceChildren(...R.CATS.map(c => el('label', {}, el('input', { type: 'radio', name: 'cat', value: c.id }), el('span', { textContent: c.short }))));
	$('kind').replaceChildren(el('option', { value: '', textContent: 'What kind?' }), ...R.KINDS.map(k => el('option', { value: k.id, textContent: k.perHour ? `${k.name} (1 per hour)` : `${k.name} (${k.credits}${k.cap ? `, at most ${k.cap} a year` : ''})` })));

	// The form shows what fits the category: hours, or the kind of publication; ethics only for verifiable ones
	function showForm() {
		const c = R.cat(catNow()), k = R.kind($('kind').value);
		$('cat-hint').textContent = c ? `${c.verifiable ? 'Verifiable. ' : 'Not verifiable. '}${c.hint}` : 'Pick the category that fits. The Guide explains each one.';
		$('kind-box').hidden = !c || c.id !== 'technical';
		const fixed = c && c.id === 'technical' && k && !k.perHour;
		$('hours-label').textContent = fixed ? 'Hours (optional)' : 'Hours';
		$('ethics-box').hidden = !c || !c.verifiable;
		if (c && !c.verifiable) $('ethics').checked = false;
		$('verif-label').firstChild.textContent = c && !c.verifiable ? 'Notes on evidence ' : 'Evidence of completion ';
		const e = formEntry();
		$('credits-line').textContent = c ? (R.credits(e) ? `${plural(R.credits(e), 'credit', 'credits')}${fixed ? ` for a ${k.name.toLowerCase()}` : ''}${k && k.cap ? `, at most ${k.cap} a year` : ''}.` : (c.id === 'technical' && !k ? 'Pick what kind, for its credits.' : 'Fill in the hours for its credits.')) : '';
	}
	const formEntry = () => ({ cat: catNow(), kind: catNow() === 'technical' ? $('kind').value : '', hours: R.num($('hours').value), credits: R.num($('hours').value) });
	document.querySelectorAll('[name=cat]').forEach(r => r.addEventListener('change', showForm));
	for (const id of ['kind', 'hours']) $(id).addEventListener('input', showForm);
	$('notes').addEventListener('input', () => fit($('notes')));

	// ── Location: type one, pick one you've used, or tap the pin to fill in where you are ──
	let lat = '', lng = '', typedFrom = '';
	$('location').addEventListener('focus', () => { typedFrom = $('location').value; });
	$('location').addEventListener('input', () => {
		if ($('location').value.trim() !== typedFrom.trim()) lat = lng = '';  // a different place than the pin found
		$('locate-status').textContent = '';
	});
	$('locate').addEventListener('click', () => {
		if (!navigator.geolocation) { $('locate-status').textContent = 'This browser can\u2019t find your location. Type a place instead.'; return; }
		$('locate').disabled = true;
		$('locate-status').textContent = 'Finding where you are…';
		navigator.geolocation.getCurrentPosition(async pos => {
			const la = Math.round(pos.coords.latitude * 1e4) / 1e4, lo = Math.round(pos.coords.longitude * 1e4) / 1e4;
			let name = '';
			try { name = await placeName(la, lo); } catch (e) {}
			$('locate').disabled = false;
			$('location').value = name || `${la}, ${lo}`;
			typedFrom = $('location').value;
			lat = la; lng = lo;
			$('locate-status').textContent = name ? 'Filled in from where you are. You can change the wording.' : 'Couldn\u2019t look up the place name, so the coordinates are filled in. You can type a name over them.';
		}, err => {
			$('locate').disabled = false;
			$('locate-status').textContent = err.code === 1 ? 'Location is off for this site. Allow it in your browser or phone settings, or type a place.' : 'Couldn\u2019t find where you are just now. Type a place instead.';
		}, { enableHighAccuracy: false, timeout: 15000, maximumAge: 600000 });
	});
	// A town or city name from OpenStreetMap; only asked when you tap the pin
	async function placeName(la, lo) {
		const r = await fetch(`https://nominatim.openstreetmap.org/reverse?format=jsonv2&zoom=10&addressdetails=1&lat=${la}&lon=${lo}`, { referrerPolicy: 'origin', headers: { 'Accept-Language': navigator.language || 'en' } });
		if (!r.ok) return '';
		const a = (await r.json()).address || {};
		const town = a.city || a.town || a.village || a.hamlet || a.municipality || a.county || '';
		const region = a.state || a.province || a.region || '';
		return [town, region && region !== town ? region : (town ? '' : a.country)].filter(Boolean).join(', ') || a.country || '';
	}
	// Where an activity was, with a map link when it came from the pin
	const apple = /iPhone|iPad|Macintosh/.test(navigator.userAgent);
	function placeLine(e) {
		if (!e.location) return null;
		const p = el('p', { className: 'small muted place', textContent: /^(online|virtual|remote|web|zoom|teams|webinar)\b/i.test(e.location.trim()) ? '\u{1F4BB} ' : '\u{1F4CD} ' });
		if (e.lat !== '' && e.lat !== undefined && e.lng !== '' && e.lng !== undefined) {
			const href = apple ? `https://maps.apple.com/?ll=${e.lat},${e.lng}&q=${encodeURIComponent(e.location)}` : `https://www.google.com/maps/search/?api=1&query=${e.lat},${e.lng}`;
			p.append(el('a', { href, target: '_blank', rel: 'noopener', textContent: e.location }));
		} else p.append(e.location);
		return p;
	}


	function clearForm(keepDate) {
		editing = null;
		if (!keepDate) $('date').value = today();
		for (const id of ['end', 'title', 'org', 'location', 'hours', 'verif', 'notes']) $(id).value = '';
		lat = lng = '';
		$('locate-status').textContent = '';
		$('kind').value = '';
		$('ethics').checked = false;
		document.querySelectorAll('[name=cat]').forEach(r => { r.checked = false; });
		$('save').textContent = 'Add activity';
		$('cancel').hidden = $('delete-row').hidden = true;
		$('editing').hidden = true;
		fit($('notes'));
		showForm();
		showClear();
	}
	// Clear: only for a new activity started here in Log, once something's been filled in
	const typed = () => ['end', 'title', 'org', 'location', 'hours', 'verif', 'notes'].some(id => $(id).value.trim()) || $('ethics').checked || !!document.querySelector('[name=cat]:checked');
	function showClear() { $('clear').hidden = !!editing || !!backTo || !typed(); }
	$('view-log').addEventListener('input', () => showClear());
	$('view-log').addEventListener('change', () => showClear());
	$('clear').addEventListener('click', () => { $('clear-dialog').showModal(); $('clear-keep').focus(); });
	$('clear-keep').addEventListener('click', () => $('clear-dialog').close());
	$('clear-go').addEventListener('click', () => { $('clear-dialog').close(); clearForm(); $('title').focus(); });
	// Editing or adding from Activities: back to the same place there afterwards
	let backTo = null;
	const fromActivities = () => { if (view() === 'history') backTo = { y: scrollY }; };
	function goBack(id) {
		if (!backTo) return false;
		const y = backTo.y;
		backTo = null;
		go('history');
		requestAnimationFrame(() => {
			scrollTo(0, y);
			const row = id && document.querySelector(`#view-history [data-id="${id}"]`);
			if (row) { row.classList.remove('flash'); void row.offsetWidth; row.classList.add('flash'); if (row.getBoundingClientRect().bottom > innerHeight || row.getBoundingClientRect().top < 0) row.scrollIntoView({ block: 'center' }); }
		});
		return true;
	}
	function edit(id) {
		const e = D.entries[id];
		if (!e) return;
		fromActivities();
		go('log');
		editing = id;
		$('date').value = e.date; $('end').value = e.end || ''; $('title').value = e.title; $('org').value = e.org || '';
		$('location').value = e.location || ''; lat = e.lat ?? ''; lng = e.lng ?? ''; $('locate-status').textContent = '';
		document.querySelectorAll('[name=cat]').forEach(r => { r.checked = r.value === e.cat; });
		$('kind').value = e.kind || '';
		$('hours').value = R.carriedFor(e) ? e.credits : e.hours === '' || e.hours === undefined ? (e.cat === 'technical' && !e.kind ? e.credits || '' : '') : e.hours;
		$('ethics').checked = !!e.ethics; $('verif').value = e.verif || ''; $('notes').value = e.notes || '';
		$('save').textContent = 'Save changes';
		$('cancel').hidden = $('delete-row').hidden = false;
		$('editing').hidden = false;
		$('editing-text').textContent = `Editing ${e.title}.`;
		showClear();
		say('');
		requestAnimationFrame(() => fit($('notes')));
		showForm();
		scrollTo({ top: 0, behavior: 'smooth' });
	}

	$('save').addEventListener('click', () => {
		const date = $('date').value, end = $('end').value, title = $('title').value.trim(), cat = catNow(), hours = R.num($('hours').value);
		const k = R.kind($('kind').value), fixed = cat === 'technical' && k && !k.perHour;
		if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return say('Pick the date it happened.');
		if (end && end < date) return say('The end date is before the start.');
		if (!title) { $('title').focus(); return say('Describe the activity, like "APEGS Ethics Module 2: Conflict of Interest".'); }
		if (!cat) return say('Pick a category.');
		const carried = editing && R.carriedFor(D.entries[editing]);
		if (cat === 'technical' && !k && !carried && !(editing && D.entries[editing].cat === 'technical' && !D.entries[editing].kind)) return say('Pick what kind of publication, patent or code work it is.');
		if (!fixed && !carried && !(hours > 0)) { $('hours').focus(); return say('Fill in the hours. One hour is one credit.'); }
		const old = editing && D.entries[editing], now = new Date().toISOString();
		const e = {
			id: editing || uuid(), date, end, title, org: $('org').value.trim(),
			...(() => { const place = $('location').value.trim().replace(/\s+/g, ' '); return { location: place, lat: place ? lat : '', lng: place ? lng : '' }; })(), cat, kind: cat === 'technical' ? (k ? k.id : '') : '',
			hours: hours > 0 ? hours : '', credits: '', ethics: R.cat(cat).verifiable && $('ethics').checked,
			verif: $('verif').value.trim(), notes: $('notes').value.trim(), logged: old ? old.logged : now, updated: now,
		};
		if (cat === 'technical' && !k && old) e.credits = old.credits;  // imported, kind unknown: keep its credits
		if (old && R.carriedFor(old)) { e.kind = old.kind; e.credits = hours > 0 ? hours : old.credits; e.hours = ''; }
		e.credits = R.credits(e);
		const same = (a, b) => ['date', 'end', 'title', 'org', 'location', 'lat', 'lng', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'notes'].every(k => String(a[k] ?? '') === String(b[k] ?? ''));
		if (old && same(old, e)) { clearForm(true); goBack(e.id); return; }  // nothing changed
		D.entries[e.id] = e;
		queue({ type: 'save', id: e.id });
		const joined = D.settings.joined;
		say((old ? 'Changes saved.' : `Added: ${plural(e.credits, 'credit', 'credits')} of ${R.cat(cat).short.toLowerCase()} in ${R.yearOf(e)}.`) + (joined && date < joined ? ' It\u2019s before you joined APEGS, so it won\u2019t count.' : ''));
		clearForm(true);
		renderYearSelect();
		renderLogSummary();
		sync();
		goBack(e.id);
	});
	$('cancel').addEventListener('click', () => { clearForm(); say(''); goBack(); });
	// Ctrl+Enter (Cmd+Enter on a Mac) anywhere in the form adds or saves the activity
	$('view-log').addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && !e.target.closest('.iso-cal')) { e.preventDefault(); $('save').click(); } });
	$('delete').addEventListener('click', () => {
		const e = D.entries[editing];
		if (!e) return;
		askDelete(e, () => { clearForm(); goBack(); removeEntry(e); });
	});
	// Ask first: what it is, and that it can be undone for a few seconds
	let onDelete = null;
	function askDelete(e, then) {
		onDelete = then;
		$('del-what').replaceChildren(el('b', { textContent: e.title }), el('br'), `${e.date} \u00b7 ${R.cat(e.cat).short} \u00b7 ${plural(R.credits(e), 'credit', 'credits')}`);
		$('del-dialog').showModal();
		$('del-cancel').focus();
	}
	$('del-go').addEventListener('click', () => { $('del-dialog').close(); const f = onDelete; onDelete = null; if (f) f(); });
	$('del-cancel').addEventListener('click', () => { onDelete = null; $('del-dialog').close(); });
	function removeEntry(e) {
		delete D.entries[e.id];
		D.deleted[e.id] = new Date().toISOString();
		queue({ type: 'delete', id: e.id });
		renderAll();
		sync();
		say(`Deleted \u201c${e.title}\u201d.`, () => {
			delete D.deleted[e.id];
			D.entries[e.id] = e;
			queue({ type: 'save', id: e.id });
			renderAll();
			sync();
			say('It\u2019s back.');
		});
	}

	// A line under the form: where this year stands
	const adjustButton = () => el('button', { type: 'button', className: 'adjust', textContent: 'Adjust annual requirements', onclick: () => openReq(showYear) });
	function renderLogSummary() {
		const y = showYear, L = ledger()[y];
		if (!L || !L.req.member) { $('log-summary').replaceChildren(); return; }
		$('log-summary').replaceChildren(el('div', { className: 'log-box' }, meters(L, true)), adjustButton());  // the button sits under the box, not in it
	}

	// ── History ──────────────────────────────────

	let count = 50, allYears = false;
	function renderFilters() {
		$('search').placeholder = allYears ? 'Search every year' : `Search ${showYear}`;
		if (!$('filter-cat').options.length) $('filter-cat').replaceChildren(el('option', { value: '', textContent: 'Any category' }), el('option', { value: 'verifiable', textContent: 'Any verifiable' }), ...R.CATS.map(c => el('option', { value: c.id, textContent: c.short })), el('option', { value: 'ethics', textContent: 'Ethics' }), el('option', { value: 'noproof', textContent: 'Verifiable, missing evidence' }));
	}
	function matches() {
		const words = $('search').value.toLowerCase().split(/\s+/).filter(Boolean), y = allYears ? '' : String(showYear), c = $('filter-cat').value;
		return list().filter(e => {
			if (y && String(R.yearOf(e)) !== y) return false;
			const cc = R.cat(e.cat);
			if (c === 'verifiable' && !cc.verifiable) return false;
			if (c === 'ethics' && !e.ethics) return false;
			if (c === 'noproof' && (!cc.verifiable || e.verif)) return false;
			if (c && !['verifiable', 'ethics', 'noproof'].includes(c) && e.cat !== c) return false;
			const hay = [e.title, e.org, e.location || '', e.verif, e.notes, cc.name].join(' ').toLowerCase();
			return words.every(w => hay.includes(w));
		});
	}
	function entryCard(e) {
		const c = R.cat(e.cat), k = R.kind(e.kind);
		const b = el('button', { type: 'button', className: 'icon-btn', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M4 20h4L19 9a2.8 2.8 0 0 0-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg>' });
		b.setAttribute('aria-label', `Edit ${e.title}`);
		b.addEventListener('click', () => edit(e.id));
		const proof = e.verif ? el('p', { className: 'small' }, el('span', { className: 'muted', textContent: 'Evidence: ' }), isLink(e.verif) ? el('a', { href: e.verif.trim(), target: '_blank', rel: 'noopener', textContent: e.verif.trim().replace(/^https?:\/\//, '').slice(0, 60) }) : e.verif) : (c.verifiable ? el('p', { className: 'small muted', textContent: 'No evidence noted yet.' }) : null);
		const card = el('article', { className: 'act' },
			el('div', { className: 'act-head' },
				el('div', {}, el('span', { className: 'muted', textContent: niceDate(e.date) + (e.end && e.end !== e.date ? ` to ${niceDate(e.end)}` : '') }), el('span', { className: 'tag' + (c.verifiable ? ' ver' : ''), textContent: c.short }), e.ethics ? el('span', { className: 'tag eth', textContent: 'Ethics' }) : null),
				b),
			el('b', { className: 'act-title' }, noEvidence(e) ? missingMark() : null, e.title),
			el('p', { className: 'small' }, [e.org, R.carriedFor(e) ? `Banked going into ${R.carriedFor(e)}` : k ? k.name : '', `${plural(R.credits(e), 'credit', 'credits')}${e.hours && !(k && !k.perHour) ? '' : (e.hours ? ` · ${e.hours} h` : '')}`].filter(Boolean).join(' · ')),
			placeLine(e),
			proof,
			e.notes ? el('p', { className: 'small notes', textContent: e.notes }) : null);
		card.dataset.id = e.id;
		return card;
	}
	// A soft shadow under the header once it's holding at the top
	new IntersectionObserver(([en]) => $('view-history').querySelector('.hist-head').classList.toggle('stuck', en.intersectionRatio < 1), { threshold: 1 }).observe((() => { const s = el('div', { style: 'height: 1px; margin: 0' }); $('view-history').prepend(s); return s; })());
	$('add-new').addEventListener('click', () => {
		fromActivities();
		clearForm();
		$('cancel').hidden = false;  // back to Activities without adding
		showClear();
		go('log');
		if (showYear !== thisYear()) $('date').value = '';  // a past year: pick the day
		scrollTo({ top: 0 });
		$('title').focus();
	});
	const layout = () => document.querySelector('[name=layout]:checked').value;
	try { const l = localStorage.getItem('cpd-layout'); if (l) document.querySelector(`[name=layout][value=${l}]`).checked = true; } catch (e) {}
	document.querySelectorAll('[name=layout]').forEach(r => r.addEventListener('change', () => { try { localStorage.setItem('cpd-layout', layout()); } catch (e) {} renderHistory(); }));
	function renderHistory() {
		const table = layout() === 'table';
		$('list-box').hidden = table;
		$('table-box').hidden = $('table-note').hidden = !table;
		if (table) return renderTable();
		renderFilters();
		const all = matches(), shown = all.slice(0, count), out = [];
		const searching = !!$('search').value.trim(), filtering = searching || $('filter-cat').value;
		const widen = el('button', { type: 'button', className: 'link', textContent: allYears ? `Just ${showYear}` : 'Search every year', onclick: () => { allYears = !allYears; count = 50; renderHistory(); } });
		$('found').replaceChildren(...(filtering || allYears ? [`${all.length === 1 ? '1 activity' : all.length + ' activities'}, ${plural(R.round(all.reduce((n, e) => n + R.credits(e), 0)), 'credit', 'credits')}${allYears ? ', every year' : ''}. `, searching || allYears ? widen : ''] : []));
		let year = 0;
		for (const e of shown) {
			if (R.yearOf(e) !== year) {
				year = R.yearOf(e);
				const inYear = all.filter(x => R.yearOf(x) === year);
				out.push(el('h2', { className: 'year-name' }, String(year), el('span', { className: 'muted', textContent: ` ${plural(R.round(inYear.reduce((n, x) => n + R.credits(x), 0)), 'credit', 'credits')}` })));
			}
			out.push(entryCard(e));
		}
		$('history').replaceChildren(...(out.length ? out : [el('p', { className: 'muted', textContent: !Object.keys(D.entries).length ? 'Nothing logged yet. Add an activity, or import your APEGS tracker in Settings.' : filtering ? 'Nothing matches.' : `Nothing logged in ${showYear}.` })]));
		$('more').hidden = all.length <= count;
	}
	let searchTimer;
	$('search').addEventListener('input', () => { clearTimeout(searchTimer); searchTimer = setTimeout(() => { count = 50; renderHistory(); }, 150); });
	$('filter-cat').addEventListener('change', () => { count = 50; renderHistory(); });
	$('more').addEventListener('click', () => { count += 50; renderHistory(); });

	// ── Activities as a table, laid out like APEGS's Annual Activity Tracker ──
	// One table per category for the year, in date order, with totals. To change one, use the pencil.

	const ICON_EDIT = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9a2.8 2.8 0 0 0-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg>';
	const ICON_BIN = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/></svg>';
	const noEvidence = e => R.cat(e.cat).verifiable && !String(e.verif || '').trim() && !R.carriedFor(e);
	const missingMark = () => { const m = el('span', { className: 'missing', textContent: '!', title: 'No evidence noted yet' }); m.setAttribute('role', 'img'); m.setAttribute('aria-label', 'No evidence noted yet'); return m; };
	const sumTd = (key, cls) => { const td = el('td', { className: cls || '' }); td.dataset.sum = key; return td; };
	function renderTable() {
		const y = showYear, items = Object.values(D.entries).filter(e => R.yearOf(e) === y).sort((a, b) => a.date.localeCompare(b.date) || (a.logged || '').localeCompare(b.logged || ''));
		const s = {}, add = (k, n) => { s[k] = R.round((s[k] || 0) + n); };
		for (const e of items) {
			const c = R.cat(e.cat), cr = R.credits(e), h = R.num(e.hours) || 0;
			add(e.cat + ':count', 1); add(e.cat + ':credits', cr); add(e.cat + ':hours', h); add('all:count', 1); add('all:credits', cr);
			if (c.verifiable) { add('ver:count', 1); add('ver:credits', cr); }
			if (e.ethics && c.verifiable) { add('eth:count', 1); add('eth:hours', h || cr); }
		}
		const n = k => fmt(s[k] || 0);
		const out = R.CATS.map(c => {
			const rows = items.filter(e => e.cat === c.id), ver = c.verifiable;
			const heads = ['Activity', 'Organizer', 'Date', 'Hours', 'Credits'].concat(ver ? ['Ethics'] : [], ['']);
			return el('section', { className: 'tsec' },
				el('h3', {}, c.name, el('span', { className: 'muted', textContent: ver ? ' verifiable' : ' non-verifiable' })),
				el('div', { className: 'table-wrap' }, el('table', { className: 'sheet-table' + (ver ? ' ver' : '') },
					el('colgroup', {}, ...['act', 'org', 'date', 'hours', 'credits'].concat(ver ? ['eth'] : [], ['tools']).map(k => el('col', { className: 'c-' + k }))),
					el('thead', {}, el('tr', {}, ...heads.map((h, i) => el('th', { scope: 'col', className: i === 3 || i === 4 ? 'num' : '', textContent: h })))),
					el('tbody', {}, ...(rows.length ? rows.map(e => tableRow(c, e)) : [el('tr', {}, el('td', { className: 'muted', colSpan: heads.length, textContent: 'None.' }))]),
						el('tr', { className: 'total' }, el('th', { scope: 'row', colSpan: 3, textContent: `Total, ${c.short.toLowerCase()}` }), el('td', { className: 'num', textContent: n(c.id + ':hours') }), el('td', { className: 'num', textContent: n(c.id + ':credits') }), el('td', { colSpan: ver ? 2 : 1 }))))));
		});
		const sumRow = (label, k, total) => el('tr', { className: total ? 'total' : '' }, el('th', { scope: 'row', textContent: label }), el('td', { textContent: n(k + ':count') }), el('td', { textContent: n(k + (k === 'eth' ? ':hours' : ':credits')) }));
		out.push(el('section', { className: 'tsec' }, el('h3', { textContent: `Credit summary, ${y}` }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'grid summary' },
				el('thead', {}, el('tr', {}, ...['Category', 'Activities', 'Credits'].map(h => el('th', { scope: 'col', textContent: h })))),
				el('tbody', {}, ...R.CATS.map(c => sumRow(c.name + (c.verifiable ? ' *' : ''), c.id)), sumRow('Verifiable', 'ver'), sumRow('Verifiable ethics (hours)', 'eth'), sumRow('Total', 'all', true)))),
			el('p', { className: 'small muted' }, '* verifiable. What to claim and bank is under ', el('button', { type: 'button', className: 'link', textContent: 'Reporting', onclick: () => go('years') }), '.')));
		$('table-body').replaceChildren(...out);
	}
	function tableRow(c, e) {
		const b1 = el('button', { type: 'button', className: 'icon-btn', innerHTML: ICON_EDIT }), b2 = el('button', { type: 'button', className: 'icon-btn', innerHTML: ICON_BIN });
		b1.setAttribute('aria-label', `Edit ${e.title}`);
		b2.setAttribute('aria-label', `Delete ${e.title}`);
		b1.addEventListener('click', () => edit(e.id));
		b2.addEventListener('click', () => askDelete(e, () => removeEntry(e)));
		const k = R.kind(e.kind);
		const tr = el('tr', {},
			el('td', { className: noEvidence(e) ? 'has-missing' : '' }, noEvidence(e) ? missingMark() : null, e.title, k ? el('div', { className: 'small muted', textContent: k.name }) : null),
			el('td', { textContent: e.org || '' }),
			el('td', { className: 'date' }, ...(e.end && e.end !== e.date ? [e.date, ' ', el('span', { className: 'to', textContent: 'to' }), el('br'), e.end] : [e.date])),
			el('td', { className: 'num', textContent: e.hours === '' || e.hours === undefined ? '' : fmt(e.hours) }),
			el('td', { className: 'num credits', textContent: fmt(R.credits(e)) }),
			c.verifiable ? el('td', { className: 'eth', textContent: e.ethics ? '\u2713' : '' }) : null,
			el('td', { className: 'tools' }, b1, b2));
		tr.dataset.id = e.id;
		return tr;
	}

	// ── Years ────────────────────────────────────

	let claimDraft = null;  // the claim being changed, until saved
	function meters(L, compact) {
		const r = L.req, t = L.totals, rows = [];
		const row = (label, have, need, ok, unit) => el('div', { className: 'meter-row' + (ok ? ' ok' : '') },
			el('span', { className: 'meter-label', textContent: label }),
			el('span', { className: 'meter' }, el('i', { style: `width: ${need ? Math.min(100, have / need * 100) : 100}%` })),
			el('span', { className: 'meter-value', textContent: `${fmt(have)} of ${fmt(need)}${unit || ''}` }),
			el('span', { className: 'meter-check', textContent: ok ? '\u2713' : '' }));
		rows.push(row('Credits', t.total, r.credits, L.met.credits));
		if (!L.old) rows.push(row('Verifiable', t.verifiable, r.verifiable, L.met.verifiable));  // the program before 2024 had no verifiable minimum
		if (r.categories) rows.push(row('Categories', t.categories, r.categories, L.met.categories));
		if (r.ethics) rows.push(row('Ethics', L.ethicsHours, 1, L.met.ethics));
		return el('div', { className: 'meters' + (compact ? ' compact' : '') }, ...rows);
	}
	function renderYears() {
		const all = ledger(), L = all[showYear], box = $('year-body');
		const change = adjustButton();
		if (!L || !L.req.member) { $('print-home').append($('print')); box.replaceChildren(el('p', { className: 'muted' }, L ? L.req.why + ' Nothing is needed this year.' : 'Nothing for this year.'), change); return; }
		const past = showYear < thisYear(), allMet = Object.values(L.met).every(Boolean);
		const status = allMet ? 'Requirements met' : L.old && !L.recorded ? 'Nothing recorded yet' : past ? 'Requirements not met' : 'In progress';
		const part = (cls, ...kids) => el('div', { className: cls }, ...kids.filter(Boolean));
		box.replaceChildren(el('div', { className: 'year-grid' },
			el('div', { className: 'yg-full year-head' }, el('h2', { textContent: String(showYear) }), el('span', { className: 'status' + (allMet ? ' ok' : L.old && !L.recorded ? '' : past ? ' bad' : ''), textContent: status })),
			part('yg-main',
				el('p', { className: 'muted small' }, [L.req.why, (L.old ? `Needed ${fmt(L.req.credits)} credits${L.req.categories ? ` from at least ${L.req.categories} categories` : ''}${L.req.ethics ? ', and an hour of verifiable ethics' : ''}.` : `Needs ${fmt(L.req.credits)} credits (${fmt(L.req.verifiable)} verifiable)${L.req.categories ? ` in ${L.req.categories} categories` : ''}${L.req.ethics ? ', and an hour of verifiable ethics' : ''}.`), showYear === thisYear() ? `Report it online by January 31, ${showYear + 1}.` : ''].filter(Boolean).join(' ')),
				meters(L),
				change,
				L.carried ? el('p', { className: 'small muted', textContent: `Includes credits carried over from the APEGS tracker. They count only from the year it says they were still banked going into.` }) : null,
				L.req.ethics && !L.met.ethics && !L.old ? el('p', { className: 'warn', textContent: `No verifiable ethics hour yet${L.ethicsHours ? ` (${fmt(L.ethicsHours)} h so far)` : ''}. Tick "Ethics" on a verifiable activity, like an APEGS ethics module.` }) : null),
			part('yg-side', earnedBlock(L)),
			...(L.old ? [part('yg-main', reportedBlock(L)), part('yg-side', el('section', { className: 'card' }, el('h3', { textContent: 'The program before 2024' }), el('p', { className: 'small muted', textContent: '80 credits a year from at least 3 of six categories, each up to its maximum, and an hour of verifiable ethics (recorded under Formal Activity). Professional Practice counted 1 credit for every 15 hours of work.' }), el('p', { className: 'small muted', textContent: 'Record here what you reported to APEGS for the year. Those years stand on their own: nothing from them banks into 2024 onwards.' })))]
				: [part('yg-main', claimBlock(L, all)), part('yg-side', bankBlock(L))]),
			...planBlock()));
	}

	function earnedBlock(L) {
		const rows = R.CATS.map(c => el('tr', {}, el('th', { scope: 'row', textContent: c.short + (c.verifiable ? ' *' : '') }), el('td', { textContent: fmt(L.earned[c.id] || 0) })));
		return el('section', { className: 'card' }, el('h3', { textContent: L.old ? `Logged here for ${L.year}` : `Earned in ${L.year}` }),
			el('table', { className: 'grid' }, el('tbody', {}, ...rows, el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), el('td', { textContent: fmt(L.earnedTotal) })))),
			el('p', { className: 'small muted', textContent: '* verifiable' }));
	}

	// What to report online: credits by category, from this year and the two before
	function claimBlock(L, all) {
		const y = L.year, years = [y - 2, y - 1, y].filter(fy => R.isOld(fy) === R.isOld(y)), claim = claimDraft || L.claim, editingClaim = !!claimDraft;  // nothing banks across into 2024
		const avail = L.avail, head = el('tr', {}, el('th', { textContent: 'Category' }), ...years.map(fy => el('th', { textContent: fy === y ? `From ${fy}` : `Banked ${fy}` })), el('th', { textContent: 'Claim' }));
		const body = R.CATS.map(c => {
			const cells = years.map(fy => {
				const have = (avail[fy] && avail[fy][c.id]) || 0, v = (claim[fy] && claim[fy][c.id]) || 0;
				if (!editingClaim) return el('td', { className: v ? '' : 'muted', textContent: v ? fmt(v) : '\u2013' });
				const input = el('input', { type: 'text', inputMode: 'decimal', value: v ? fmt(v) : '', placeholder: have ? `of ${fmt(have)}` : '0', className: 'claim-input' });  // any amount: what you reported in APEGS Central, even if it isn't all logged here
				input.setAttribute('aria-label', `${c.short} from ${fy}`);
				input.addEventListener('input', () => {
					const n = R.num(input.value);
					claimDraft[fy] = claimDraft[fy] || {};
					if (n > 0) claimDraft[fy][c.id] = n; else delete claimDraft[fy][c.id];
					updateClaimTotals();
				});
				return el('td', {}, input);
			});
			return el('tr', {}, el('th', { scope: 'row', textContent: c.short + (c.verifiable ? ' *' : '') }), ...cells, (() => { const td = el('td', { className: 'claim-total' }); td.dataset.cat = c.id; return td; })());
		});
		const totalsRow = el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), ...years.map(() => el('td')), el('td', { id: 'claim-sum' }));
		// The ethics hour: reported in APEGS Central as done, whether or not the activity is logged here
		const ticked = !!(claim[y] && claim[y].ethics), logged = L.ethicsHours >= 1 && !ticked;
		// Its own line under the table, not in the banked columns: the ethics hour is needed every year and can't be banked
		let ethLine;
		if (editingClaim) {
			const box = el('input', { type: 'checkbox', className: 'box-check', id: 'claim-ethics', checked: ticked });
			box.addEventListener('change', () => { claimDraft[y] = claimDraft[y] || {}; if (box.checked) claimDraft[y].ethics = 1; else delete claimDraft[y].ethics; });
			ethLine = el('div', { className: 'eth-line' }, el('span', { className: 'eth-name', textContent: `Ethics hour for ${y}` }), el('label', { className: 'check' }, box, 'Reported as done'));
		} else ethLine = el('div', { className: 'eth-line' }, el('span', { className: 'eth-name', textContent: `Ethics hour for ${y}` }), el('span', { className: ticked || logged ? 'eth-ok' : 'muted', textContent: ticked ? '\u2713 Reported as done' : logged ? '\u2713 Done (logged here)' : 'Not done yet' }));
		ethLine.append(el('span', { className: 'small muted eth-why', textContent: 'Needed every year; it can\u2019t be banked.' }));
		const t = R.claimTotals(claim);
		const note = editingClaim ? 'Fill in what you reported in APEGS Central, for each category and the year the credits are from. Any amount works, even if the activities aren\u2019t logged here.' : L.recorded ? 'This is what you recorded as reported online.' : 'Suggested: what to report online, using your oldest banked credits first so the fewest expire. Mark it as reported once you\u2019ve entered it in APEGS Central, or change it first.';
		const buttons = editingClaim
			? [el('button', { type: 'button', className: 'main', textContent: 'Save claim', onclick: () => { const c = {}; for (const [fy, cats] of Object.entries(claimDraft)) { const k = Object.fromEntries(Object.entries(cats).filter(([, v]) => v > 0)); if (Object.keys(k).length) c[fy] = k; } D.claims[y] = c; stamp('claims', y); claimDraft = null; queue({ type: 'claims' }); renderYears(); sync(); } }),
				el('button', { type: 'button', textContent: 'Cancel', onclick: () => { claimDraft = null; renderYears(); } }),
				el('button', { type: 'button', textContent: 'Use suggestion', onclick: () => { claimDraft = JSON.parse(JSON.stringify(R.suggest(L.req, L.avail, y))); renderYears(); } })]
			: [el('button', { type: 'button', className: L.recorded ? '' : 'main', textContent: L.recorded ? 'Change' : 'Mark as reported', onclick: () => { if (L.recorded) { claimDraft = JSON.parse(JSON.stringify(claim)); renderYears(); } else { D.claims[y] = JSON.parse(JSON.stringify(claim)); stamp('claims', y); queue({ type: 'claims' }); renderYears(); sync(); } } }),
				!L.recorded ? el('button', { type: 'button', textContent: 'Enter manually', onclick: () => { claimDraft = JSON.parse(JSON.stringify(claim)); renderYears(); } }) : null,
				L.recorded ? el('button', { type: 'button', className: 'quiet', textContent: 'Go back to the suggestion', onclick: () => { if (!confirm(`Forget what you recorded for ${y}, and go back to the suggestion?`)) return; delete D.claims[y]; stamp('claims', y); queue({ type: 'claims' }); renderYears(); sync(); } }) : null];
		const block = el('section', { className: 'card' }, el('h3', { textContent: 'What to report online' }),
			el('p', { className: 'small muted', textContent: note }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'grid claim' }, el('thead', {}, head), el('tbody', {}, ...body, totalsRow))),
			ethLine,
			el('p', { className: 'small muted', textContent: `* verifiable. Claimed: ${plural(t.total, 'credit', 'credits')}, ${fmt(t.verifiable)} verifiable, in ${t.categories} ${t.categories === 1 ? 'category' : 'categories'}.`, id: 'claim-line' }),
			L.over.length ? el('p', { className: 'small muted', textContent: `More than is logged here: ${L.over.map(o => `${fmt(o.by)} ${R.cat(o.cat).short.toLowerCase()} from ${o.year}`).join(', ')}. That\u2019s fine if it\u2019s what you reported; nothing is left banked from there.` }) : null,
			el('div', { className: 'row' }, ...buttons.filter(Boolean)));
		requestAnimationFrame(updateClaimTotals);
		return block;
		function updateClaimTotals() {
			const c = claimDraft || claim;
			for (const td of document.querySelectorAll('.claim-total')) {
				const n = R.round(years.reduce((s, fy) => s + ((c[fy] && c[fy][td.dataset.cat]) || 0), 0));
				td.textContent = n ? fmt(n) : '\u2013';
			}
			const tt = R.claimTotals(c), sum = $('claim-sum'), line = $('claim-line');
			if (sum) sum.textContent = fmt(tt.total);
			if (line) line.textContent = `* verifiable. Claimed: ${plural(tt.total, 'credit', 'credits')}, ${fmt(tt.verifiable)} verifiable, in ${tt.categories} ${tt.categories === 1 ? 'category' : 'categories'}.`;
		}
	}

	// Before 2024: what you reported, laid out like APEGS Central's form at the time
	function reportedBlock(L) {
		const y = L.year, rep = Object.assign({}, L.reported);
		const box = (c) => {
			const one = n => Number(n).toFixed(1);  // one decimal place, like APEGS Central
			const i = el('input', { type: 'text', inputMode: 'decimal', className: 'claim-input', value: rep[c.id] ? one(rep[c.id]) : '', placeholder: '0.0' });
			i.setAttribute('aria-label', `${c.name}, credits reported`);
			i.addEventListener('input', () => { const n = R.num(i.value); if (n > 0) rep[c.id] = R.round(n); else delete rep[c.id]; update(); });
			i.addEventListener('blur', () => { const n = R.num(i.value); i.value = n > 0 ? one(n) : ''; });
			return i;
		};
		const eth = el('input', { type: 'checkbox', className: 'box-check', checked: !!rep.ethics, id: 'rep-ethics' });
		eth.addEventListener('change', () => { if (eth.checked) rep.ethics = 1; else delete rep.ethics; update(); });
		const logged = c => { const n = c.id === 'practice' ? 0 : (L.earned[c.id] || 0); return n ? `${fmt(n)} logged` : ''; };
		const totalBox = el('span', { className: 'total-box' }), totalCell = el('td', {}, totalBox), line = el('p', { className: 'small muted' });
		const save = el('button', { type: 'button', className: 'main', textContent: L.recorded ? 'Save changes' : 'Save as reported', disabled: true, onclick: () => {
			const clean = Object.fromEntries(Object.entries(rep).filter(([, v]) => v > 0));
			if (Object.keys(clean).length) D.claims[y] = { [y]: clean }; else delete D.claims[y];
			stamp('claims', y); queue({ type: 'claims' }); renderYears(); sync();
			say(`Saved what you reported for ${y}.`);
		} });
		const start = JSON.stringify(L.reported);
		function update() {
			const t = R.oldTotals(rep);
			totalBox.textContent = t.total.toFixed(1);
			const over = R.OLD_CATS.filter(c => (rep[c.id] || 0) > c.max).map(c => c.name);
			line.textContent = `${fmt(t.total)} of ${fmt(L.req.credits)} credits, in ${t.categories} of ${L.req.categories} categories, ethics ${t.ethics ? 'done' : 'not ticked'}.` + (over.length ? ` Over the maximum, so only the maximum counts: ${over.join(', ')}.` : '');
			save.disabled = JSON.stringify(Object.fromEntries(Object.entries(rep).filter(([, v]) => v > 0))) === start;
		}
		const block = el('section', { className: 'card' }, el('h3', { textContent: `What you reported for ${y}` }),
			el('p', { className: 'small muted', textContent: 'The credits you entered in APEGS Central for the year, so they\u2019re kept with your log. Activities logged here are shown for comparison.' }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'grid claim reported' },
				el('thead', {}, el('tr', {}, ...['Category', 'Credits', '', ''].map(h => el('th', { textContent: h })))),
				el('tbody', {},
					el('tr', {}, el('th', { scope: 'row' }, el('label', { htmlFor: 'rep-ethics', textContent: 'Ethics training' })), el('td', {}, el('span', { className: 'check-cell' }, eth)), el('td', {}, el('label', { htmlFor: 'rep-ethics', className: 'muted small', textContent: 'Yes' })), el('td')),
					...R.OLD_CATS.map(c => el('tr', {}, el('th', { scope: 'row', textContent: c.name }), el('td', {}, box(c)), el('td', { className: 'muted small', textContent: `max ${c.max}` }), el('td', { className: 'muted small', textContent: logged(c) }))),
					el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), totalCell, el('td'), el('td'))))),
			line,
			el('div', { className: 'row' }, save));
		update();
		return block;
	}

	function bankBlock(L) {
		const y = L.year, rows = [];
		for (const fy of [y - 1, y]) {
			const b = L.bank[fy];
			if (!b) continue;
			for (const c of R.CATS) if (b[c.id]) rows.push(el('tr', {}, el('td', { textContent: c.short + (c.verifiable ? ' *' : '') }), el('td', { textContent: fmt(b[c.id]) }), el('td', { textContent: String(fy) }), el('td', { textContent: `End of ${fy + 2}` })));
		}
		const exp = Object.entries(L.expiring);
		return el('section', { className: 'card' }, el('h3', { textContent: `Banked after ${y}` }),
			rows.length ? el('div', { className: 'table-wrap' }, el('table', { className: 'grid' }, el('thead', {}, el('tr', {}, ...['Category', 'Credits', 'Earned', 'Expires'].map(t => el('th', { textContent: t })))), el('tbody', {}, ...rows))) : el('p', { className: 'muted', textContent: 'Nothing banked.' }),
			exp.length ? el('p', { className: 'small muted', textContent: `Expired at the end of ${y}, unused from ${y - 2}: ${exp.map(([c, v]) => `${fmt(v)} ${R.cat(c).short.toLowerCase()}`).join(', ')}.` }) : null,
			el('p', { className: 'small muted', textContent: 'Banked credits last two years after the year they were earned. The ethics hour can\u2019t be banked.' }));
	}

	// The CPD Plan for the year: needed by APEGS, kept here and printed with the year
	let editingPlan = false;
	function planBlock() {
		const y = showYear, p = D.plans[y] || {}, has = !!(p.job || p.area || p.planned || p.goals);
		if (!has) editingPlan = true;
		const field = (id, label, value, hint) => el('div', {}, el('label', { htmlFor: id }, label, hint ? el('span', { className: 'muted', style: 'font-weight: 400', textContent: ` ${hint}` }) : null), el('textarea', { id, rows: id === 'plan-job' ? 1 : 3, value: value || '' }));
		const prev = D.plans[y - 1];
		const form = el('section', { className: 'card plan' }, el('h3', { textContent: `CPD Plan for ${y}` }),
			el('p', { className: 'small muted', textContent: 'APEGS asks for a written plan each year: your job title, area of practice, and the learning you plan to do.' }),
			field('plan-job', 'Job title', p.job, '(if it changed during the year, one per line, with when)'),
			field('plan-area', 'Area of practice', p.area),
			field('plan-goals', 'Goals', p.goals, '(optional)'),
			field('plan-list', 'Planned activities', p.planned, '(one per line)'));
		form.querySelectorAll('textarea').forEach(i => { i.readOnly = !editingPlan; i.classList.toggle('locked', !editingPlan); i.addEventListener('input', () => fit(i)); });
		requestAnimationFrame(() => form.querySelectorAll('textarea').forEach(fit));
		const save = el('button', { type: 'button', className: 'main', textContent: 'Save plan', disabled: !editingPlan, onclick: () => {
			D.plans[y] = { job: $('plan-job').value.trim(), area: $('plan-area').value.trim(), goals: $('plan-goals').value.trim(), planned: $('plan-list').value.trim(), updated: new Date().toISOString() };
			editingPlan = false; queue({ type: 'plans' }); renderYears(); sync();
		} });
		const side = el('div', { className: 'plan-side' },
			el('div', { className: 'row' }, save,
				el('button', { type: 'button', textContent: editingPlan && has ? 'Cancel' : 'Edit', disabled: !has, onclick: () => { editingPlan = !editingPlan; renderYears(); } }),
				!has && prev ? el('button', { type: 'button', textContent: `Start from ${y - 1}\u2019s`, onclick: () => { D.plans[y] = Object.assign({}, prev, { updated: new Date().toISOString() }); editingPlan = true; renderYears(); } }) : null),
			el('div', { className: 'print-side' }, el('h3', { textContent: `Report for ${y}` }), el('p', { className: 'small muted', textContent: 'A report of the year for APEGS: your details, requirements, activities, credits, claims, bank and plan, with a line to sign. For an audit, the evidence list shows each verifiable activity and the document that proves it. Or download the year\u2019s activities as a spreadsheet.' }), el('div', { className: 'row' }, $('print'), el('button', { type: 'button', id: 'year-evidence', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M9 11l2 2 4-4"/><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/></svg><span>Print evidence list</span>', onclick: () => { buildEvidence(y); setTimeout(() => print(), 50); } }), el('button', { type: 'button', id: 'year-csv', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg><span>Download CSV</span>', onclick: () => downloadCsv(Object.values(D.entries).filter(e => R.yearOf(e) === y), `cpd-activities-${y}.csv`) }))));
		return [el('div', { className: 'yg-main' }, form), el('div', { className: 'yg-side' }, side)];
	}

	// ── Printing a year ──────────────────────────

	$('print').addEventListener('click', () => { buildPrint(showYear); setTimeout(() => print(), 50); });
	function buildPrint(y) {
		const L = ledger()[y], s = D.settings, p = D.plans[y] || {};
		const items = Object.values(D.entries).filter(e => R.yearOf(e) === y).sort((a, b) => a.date.localeCompare(b.date));
		const tr = (cells, th) => el('tr', {}, ...cells.map(c => el(th ? 'th' : 'td', { textContent: c })));
		const t = L ? L.totals : { total: 0, verifiable: 0, categories: 0 };
		const out = [
			el('h1', { textContent: `Continuing Professional Development, ${y}` }),
			el('p', { className: 'p-sub', textContent: 'Annual activity record for APEGS' }),
			el('table', { className: 'p-details' }, el('tbody', {},
				tr(['Name', s.name || '']), tr(['Member number', s.number || '']), designationFor(y) ? tr(['Designation', designationFor(y)]) : null, tr(['Reporting year', String(y)]),
				p.job ? tr(['Job title', p.job]) : null, p.area ? tr(['Area of practice', p.area]) : null)),
		];
		if (L && L.req.member) {
			out.push(el('h2', { textContent: 'Requirements' }), el('table', {}, el('thead', {}, tr(['', 'Needed', 'Claimed'], true)), el('tbody', {},
				tr(['Credits', fmt(L.req.credits), fmt(t.total)]),
				L.old ? null : tr(['Verifiable credits', fmt(L.req.verifiable), fmt(t.verifiable)]),
				L.req.categories ? tr(['Categories', String(L.req.categories), String(t.categories)]) : null,
				L.req.ethics ? tr(['Verifiable ethics (hours)', '1', fmt(L.ethicsHours)]) : null)),
			L.req.why ? el('p', { className: 'p-note', textContent: L.req.why }) : null);
		}
		out.push(el('h2', { textContent: 'Activities' }),
			items.length ? el('table', { className: 'p-acts' }, el('colgroup', {}, ...['date', 'act', 'org', 'cat', 'hrs', 'cr'].map(k => el('col', { className: 'p-' + k }))), el('thead', {}, tr(['Date', 'Activity', 'Organizer', 'Category', 'Hours', 'Credits'], true)), el('tbody', {},
				...items.map(e => { const c = R.cat(e.cat), k = R.kind(e.kind); return el('tr', {}, el('td', {}, e.date, e.end && e.end !== e.date ? el('div', { className: 'p-note', textContent: `to ${e.end}` }) : null), el('td', {}, e.title, e.ethics ? el('span', { className: 'p-eth', textContent: ' (ethics)' }) : null, k ? el('div', { className: 'p-note', textContent: k.name }) : null, e.notes ? el('div', { className: 'p-note', textContent: e.notes }) : null), el('td', {}, e.org || '', e.location ? el('div', { className: 'p-note', textContent: e.location }) : null), el('td', {}, c.name, c.verifiable ? el('div', { className: 'p-note', textContent: 'Verifiable' }) : null), el('td', { className: 'p-num', textContent: e.hours === '' || e.hours === undefined ? '' : fmt(e.hours) }), el('td', { className: 'p-num', textContent: fmt(R.credits(e)) })); }))) : el('p', { textContent: 'No activities logged.' }));
		if (L && L.old) {
			// Before 2024: what was reported, each category up to its maximum
			const rep = L.reported || {};
			out.push(el('h2', { textContent: 'Reported to APEGS' }), el('table', {}, el('thead', {}, tr(['Category', 'Maximum', 'Reported', 'Counted'], true)), el('tbody', {},
				tr(['Ethics training', '', rep.ethics ? 'Yes' : 'No', '']),
				...R.OLD_CATS.map(c => { const v = R.num(rep[c.id]) || 0; return tr([c.name, String(c.max), v ? fmt(v) : '', v ? fmt(Math.min(v, c.max)) : '']); }),
				tr(['Total', '', '', fmt(t.total)]))),
				el('p', { className: 'p-note', textContent: L.recorded ? 'Under the CPD program before 2024: 80 credits from at least 3 categories, and an hour of verifiable ethics.' : 'Nothing recorded as reported for this year.' }));
		}
		if (L && !L.old) {
			out.push(el('h2', { textContent: 'Credits by category' }), el('table', {}, el('thead', {}, tr(['Category', `Earned in ${y}`, `Claimed from ${y - 2}`, `Claimed from ${y - 1}`, `Claimed from ${y}`, 'Total claimed'], true)), el('tbody', {},
				...R.CATS.map(c => { const g = fy => (L.claim[fy] && L.claim[fy][c.id]) || 0; return tr([c.name + (c.verifiable ? ' (verifiable)' : ''), fmt(L.earned[c.id] || 0), fmt(g(y - 2)), fmt(g(y - 1)), fmt(g(y)), fmt(g(y - 2) + g(y - 1) + g(y))]); }),
				tr(['Total', fmt(L.earnedTotal), '', '', '', fmt(t.total)]))),
			el('p', { className: 'p-note', textContent: L.recorded ? 'Claimed: as reported online.' : 'Claimed: suggested, not yet recorded as reported.' }));
			const bankRows = [];
			for (const fy of [y - 1, y]) if (L.bank[fy]) for (const c of R.CATS) if (L.bank[fy][c.id]) bankRows.push(tr([c.name, fmt(L.bank[fy][c.id]), String(fy), `End of ${fy + 2}`]));
			out.push(el('h2', { textContent: `Banked after ${y}` }), bankRows.length ? el('table', {}, el('thead', {}, tr(['Category', 'Credits', 'Earned', 'Expires'], true)), el('tbody', {}, ...bankRows)) : el('p', { textContent: 'Nothing banked.' }));
			const exp = Object.entries(L.expiring);
			if (exp.length) out.push(el('p', { className: 'p-note', textContent: `Expired unused at the end of ${y}, from ${y - 2}: ${exp.map(([c, v]) => `${fmt(v)} ${R.cat(c).name}`).join(', ')}.` }));
		}
		if (p.planned || p.goals) out.push(el('h2', { textContent: `CPD Plan for ${y}` }), p.goals ? el('p', { className: 'p-pre', textContent: p.goals }) : null, p.planned ? el('ul', {}, ...p.planned.split('\n').map(l => l.trim()).filter(Boolean).map(l => el('li', { textContent: l.replace(/^[-•*]\s*/, '') }))) : null);
		out.push(el('p', { className: 'p-cert', textContent: 'I certify that the information above is true and correct.' }),
			el('div', { className: 'p-sign' }, el('span', { textContent: 'Signature' }), el('span', { textContent: 'Date' })),
			el('p', { className: 'p-foot' }, `Printed on ${today()}`, el('br'), L && L.old ? 'Requirements follow the APEGS Continuing Professional Development Program, March 2021.' : 'Requirements follow the APEGS Continuing Professional Development Program, January 2026.'));
		$('print-sheet').replaceChildren(...out.filter(Boolean));
	}
	addEventListener('beforeprint', () => { if (!$('print-sheet').childElementCount) buildPrint(showYear); });
	addEventListener('afterprint', () => $('print-sheet').replaceChildren());

	// For an audit: each verifiable activity and the document that shows it, with a box to tick once it's attached
	function buildEvidence(y) {
		const s = D.settings, items = Object.values(D.entries).filter(e => R.yearOf(e) === y && R.cat(e.cat).verifiable && !R.carriedFor(e)).sort((a, b) => a.date.localeCompare(b.date));
		const missing = items.filter(noEvidence).length;
		const out = [
			el('h1', { textContent: `Evidence of completion, ${y}` }),
			el('p', { className: 'p-sub', textContent: `Verifiable activities, and the document that shows each one${s.name ? `. ${s.name}` : ''}${s.number ? `, member ${s.number}` : ''}.` }),
			items.length ? el('table', { className: 'p-acts p-evlist' },
				el('colgroup', {}, ...['tick', 'date', 'act', 'cat', 'cr', 'ev'].map(k => el('col', { className: 'e-' + k }))),
				el('thead', {}, el('tr', {}, ...['', 'Date', 'Activity', 'Category', 'Credits', 'Evidence'].map(h => el('th', { textContent: h })))),
				el('tbody', {}, ...items.map(e => el('tr', {},
					el('td', { className: 'p-box' }, el('span', { className: 'p-check' })),
					el('td', {}, e.date, e.end && e.end !== e.date ? el('div', { className: 'p-note', textContent: `to ${e.end}` }) : null),
					el('td', {}, e.title, e.org ? el('div', { className: 'p-note', textContent: e.org }) : null),
					el('td', { textContent: R.cat(e.cat).short + (e.ethics ? ', ethics' : '') }),
					el('td', { className: 'p-num', textContent: fmt(R.credits(e)) }),
					el('td', { className: noEvidence(e) ? 'p-missing' : '', textContent: noEvidence(e) ? 'Not noted yet' : e.verif }))))) : el('p', { textContent: 'No verifiable activities logged this year.' }),
			missing ? el('p', { className: 'p-note', textContent: `${missing} ${missing === 1 ? 'activity has' : 'activities have'} no evidence noted. Add what it is and where it's kept in the tracker.` }) : null,
			el('p', { className: 'p-foot' }, `Printed on ${today()}`, el('br'), 'APEGS may ask for proof of verifiable activities in a CPD audit: certificates, transcripts, attendance records or agendas.'),
		];
		$('print-sheet').replaceChildren(...out.filter(Boolean));
	}

	// ── A bubble above Settings until a Sheet is connected ──

	// Closing it hides it until the page is opened again
	let nudgeClosed = false;
	function showNudge() {
		$('nudge').hidden = connected() || fileMode() || nudgeClosed;
	}
	$('nudge-close').addEventListener('click', () => {
		nudgeClosed = true;
		$('nudge').hidden = true;
	});
	$('nudge-settings').addEventListener('click', () => $('open-settings').click());

	// ── Pop-ups ──────────────────────────────────

	// Opening a pop-up focuses the pop-up itself, so Done isn't highlighted
	const showModal = HTMLDialogElement.prototype.showModal;
	HTMLDialogElement.prototype.showModal = function () {
		showModal.call(this);
		this.tabIndex = -1;
		this.focus({ preventScroll: true });
	};
	// iPhone: keep pop-ups above the keyboard, and their header (with Done) in view
	(function () {
		const vv = window.visualViewport;
		if (vv) {
			// With the keyboard up, Safari shifts the page; an open pop-up is placed in what's actually
			// on screen, above the keyboard, so the box you're typing in stays visible
			const fit = () => {
				document.documentElement.style.setProperty('--vh', vv.height + 'px');
				const keyboard = vv.height < innerHeight - 80;
				document.querySelectorAll('dialog[open]').forEach(d => {
					if (keyboard) Object.assign(d.style, { top: vv.offsetTop + 8 + 'px', bottom: 'auto', margin: '0 auto', maxHeight: vv.height - 16 + 'px' });
					else Object.assign(d.style, { top: '', bottom: '', margin: '', maxHeight: '' });
					const f = d.querySelector(':focus');
					if (keyboard && f && f.matches('input, textarea, select')) { d.scrollTop = 0; f.scrollIntoView({ block: 'nearest' }); }
				});
			};
			vv.addEventListener('resize', fit);
			vv.addEventListener('scroll', fit);
			fit();
		}
		document.querySelectorAll('dialog').forEach(d => {
			d.addEventListener('scroll', () => { if (d.scrollTop) d.scrollTop = 0; });
			d.addEventListener('focusin', e => {
				const body = d.querySelector('.dialog-body');
				if (body && body.contains(e.target)) setTimeout(() => { d.scrollTop = 0; e.target.scrollIntoView({ block: 'nearest' }); }, 300);
			});
		});
	})();
	document.querySelectorAll('dialog').forEach(d => {
		d.querySelector('[data-close]').addEventListener('click', () => d.close());
		d.addEventListener('click', e => { if (e.target === d) d.close(); });
	});
	$('open-guide').addEventListener('click', () => $('guide').showModal());
	$('open-settings').addEventListener('click', () => {
		showFile();
		fillConnection();
		$('settings').showModal();
	});
	$('open-user').addEventListener('click', () => {
		fillDetails();
		$('details-status').textContent = '';
		$('user').showModal();
	});

	// ── User: your details ───────────────────────

	let editingDetails = false;
	const DETAIL_IDS = ['set-name', 'set-number', 'set-joined'];
	// Designations over time, kept as lines of "date designation" (a line with no date: from the start)
	const designations = text => String(text || '').split('\n').map(l => l.trim()).filter(Boolean).map(l => { const m = l.match(/^(\d{4}-\d{2}-\d{2})\s+(.+)$/); return m ? { from: m[1], name: m[2].trim() } : { from: '', name: l }; }).sort((a, b) => a.from.localeCompare(b.from));
	// The designation you held in a year: the one in force on January 1, then any that started during it
	function designationFor(y) {
		const list = designations(D.settings.designation), start = `${y}-01-01`, end = `${y}-12-31`;
		const before = list.filter(d => d.from <= start).pop(), during = list.filter(d => d.from > start && d.from <= end);
		if (!before && during.length <= 1) return during.length ? during[0].name : '';  // the year you got your first
		return (before ? [before.name] : []).concat(during.map(d => `${d.name} from ${d.from}`)).join(', then ');
	}

	function desRow(d) {
		const name = el('input', { type: 'text', autocomplete: 'off', placeholder: 'P.Geo., P.Eng., GIT\u2026', value: d ? d.name : '' });
		const from = el('input', { type: 'date', value: d ? d.from : '' });
		const bin = el('button', { type: 'button', className: 'icon-btn', innerHTML: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/></svg>', onclick: () => { row.remove(); } });
		name.setAttribute('aria-label', 'Designation'); from.setAttribute('aria-label', 'From'); bin.setAttribute('aria-label', 'Remove this designation');
		const row = el('div', { className: 'des-row' }, name, el('label', { className: 'des-from' }, el('span', { textContent: 'from' }), from), bin);
		return row;
	}
	function fillDetails() {
		const s = D.settings;
		$('set-name').value = s.name || ''; $('set-number').value = s.number || ''; $('set-joined').value = s.joined || '';
		const list = designations(s.designation);
		$('des-rows').replaceChildren(...(list.length ? list : [null]).map(desRow));
		editingDetails = !(s.name || s.number || s.joined);
		showDetails();
	}
	function showDetails() {
		const locked = !editingDetails;
		for (const id of DETAIL_IDS) { $(id).readOnly = locked; $(id).classList.toggle('locked', locked); }
		$('des-rows').querySelectorAll('input').forEach(i => { i.readOnly = locked; i.classList.toggle('locked', locked); });
		$('des-rows').classList.toggle('locked', locked);
		$('des-add').hidden = locked;
		$('save-details').disabled = locked;
		$('edit-details').disabled = !(D.settings.name || D.settings.number || D.settings.joined);
		$('edit-details').textContent = editingDetails ? 'Cancel' : 'Edit';
	}
	$('des-add').addEventListener('click', () => { const r = desRow(null); $('des-rows').append(r); r.querySelector('input').focus(); });
	$('edit-details').addEventListener('click', () => { if (editingDetails) { fillDetails(); editingDetails = false; showDetails(); } else { editingDetails = true; showDetails(); $('set-name').focus(); } $('details-status').textContent = ''; });
	$('save-details').addEventListener('click', () => {
		const joined = $('set-joined').value;
		if (joined && joined > today()) { $('details-status').textContent = 'The date you joined is in the future.'; return; }
		const des = [...$('des-rows').querySelectorAll('.des-row')].map(r => { const [n, f] = r.querySelectorAll('input'); return { name: n.value.trim(), from: f.value }; }).filter(d => d.name);
		if (des.filter(d => !d.from).length > 1) { $('details-status').textContent = 'Give each designation after the first the date it started.'; return; }
		D.settings = { name: $('set-name').value.trim(), number: $('set-number').value.trim(), designation: des.sort((a, b) => a.from.localeCompare(b.from)).map(d => (d.from ? d.from + ' ' : '') + d.name).join('\n'), joined };
		editingDetails = false;
		stamp('settings');
		queue({ type: 'settings' });
		showDetails();
		const first = joined ? R.requirement(Number(joined.slice(0, 4)), D.settings, D.reqs) : null;
		$('details-status').textContent = 'Saved.' + (first ? ` ${first.why} In ${joined.slice(0, 4)} you needed ${fmt(first.credits)} credits.` : '');
		renderAll();
		sync();
	});

	// ── Settings: a year with different requirements ──

	function reqText(r) { return `${fmt(r.credits)} credits, ${fmt(r.verifiable)} verifiable, from ${fmt(r.categories)} ${Number(r.categories) === 1 ? 'category' : 'categories'}${r.ethics === false ? ', no ethics hour' : ', plus an hour of ethics'}`; }
	// A pop-up for one year: shows what the year needs without a change, starts from that, and says what it will be
	function openReq(y) {
		const first = Math.min(firstYear(), thisYear() - 5), last = Math.max(lastYear(), thisYear()) + 1;
		$('req-year').replaceChildren(...Array.from({ length: last - first + 1 }, (_, i) => last - i).map(n => el('option', { value: n, textContent: n + (D.reqs[n] ? ' (changed)' : ''), selected: n === y })));
		fillReq();
		$('req-dialog').showModal();
	}
	function fillReq() {
		const y = Number($('req-year').value), o = D.reqs[y], std = R.requirement(y, D.settings, {}), v = o || std;
		$('req-standard').textContent = !std.member ? `${std.why} Nothing is needed that year unless you set it here.` : `Without a change, ${y} needs ${reqText(std)}.${std.why ? ' ' + std.why : ''}`;
		$('req-credits').value = fmt(v.credits); $('req-verifiable').value = fmt(v.verifiable); $('req-categories').value = fmt(v.categories);
		$('req-ethics').checked = v.ethics !== false;
		$('req-reason').value = o ? o.reason || '' : '';
		$('req-remove').hidden = !o;
		reqPreview();
	}
	function reqDraft() { return { credits: R.num($('req-credits').value), verifiable: R.num($('req-verifiable').value), categories: R.num($('req-categories').value), ethics: $('req-ethics').checked, reason: $('req-reason').value.trim() }; }
	function reqPreview() {
		const y = Number($('req-year').value), d = reqDraft();
		const bad = d.credits === '' || d.verifiable === '' || d.categories === '' ? 'Fill in all three numbers. Use 0 for none.' : d.verifiable > d.credits ? 'Verifiable credits can\u2019t be more than the total.' : d.categories > 5 ? 'There are only 5 categories.' : '';
		$('req-preview').textContent = bad || `With this, ${y} will need ${reqText(d)}.`;
		$('req-preview').classList.toggle('warn', !!bad);
		$('req-add').disabled = !!bad;
	}
	$('req-year').addEventListener('change', fillReq);
	for (const id of ['req-credits', 'req-verifiable', 'req-categories', 'req-ethics']) $(id).addEventListener('input', reqPreview);
	$('req-add').addEventListener('click', () => {
		const y = Number($('req-year').value), d = reqDraft();
		D.reqs[y] = d;
		stamp('reqs', y);
		queue({ type: 'reqs' });
		$('req-dialog').close();
		renderAll(); sync();
		say(`Saved: ${y} needs ${reqText(d)}.`);
	});
	$('req-remove').addEventListener('click', () => {
		const y = Number($('req-year').value);
		delete D.reqs[y];
		stamp('reqs', y);
		queue({ type: 'reqs' });
		$('req-dialog').close();
		renderAll(); sync();
		say(`${y} is back to the standard requirements.`);
	});

	// ── The Sheet connection ─────────────────────
	// Once connected, the address and key are locked until you tap Edit.

	let editingSheet = false;
	function showConnection(message) {
		const on = connected(), locked = on && !editingSheet;
		for (const id of ['url', 'key']) { $(id).readOnly = locked; $(id).classList.toggle('locked', locked); }
		$('connect').disabled = locked;
		$('edit-sheet').disabled = !on;
		$('edit-sheet').textContent = editingSheet ? 'Cancel' : 'Edit';
		$('disconnect').hidden = !(on && editingSheet);
		$('sheet-state').className = 'sheet-state' + (on ? ' on' : '') + (on && problem && problem !== 'offline' ? ' trouble' : '');
		$('sheet-state-text').textContent = !on ? 'Not connected' : problem === 'key' ? 'Key not accepted' : problem && problem !== 'offline' ? 'Connected, but not syncing' : problem === 'offline' ? 'Connected, offline for now' : 'Sync is on';
		$('connect-status').textContent = message !== undefined ? message : on ? $('sync').textContent : 'Paste in the address and key from setting up sync, then tap Save. The Guide shows how.';
	}
	function fillConnection() {
		$('url').value = C.url;
		$('key').value = C.key;
		editingSheet = false;
		showConnection();
	}
	document.querySelectorAll('[data-open-guide]').forEach(b => b.addEventListener('click', () => {
		$('settings').close();
		$('guide').showModal();
		const at = $(b.dataset.openGuide || 'guide-setup');
		if (at) at.scrollIntoView({ block: 'start' });
	}));
	$('edit-sheet').addEventListener('click', () => {
		if (editingSheet) return fillConnection();
		editingSheet = true;
		showConnection('Change the address or key, then tap Save.');
		$('url').focus();
	});
	$('connect').addEventListener('click', async () => {
		const url = $('url').value.trim(), key = $('key').value.trim();
		if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url)) { showConnection('That address doesn\u2019t look right. It starts with https://script.google.com/macros/s/ and ends with /exec.'); return; }
		if (!key) { showConnection('Paste in the key too.'); return; }
		C = { url, key };
		keepSheet();
		D.mergeNext = true;  // a device with its own log: keep what's newer on each side
		editingSheet = false;
		showConnection('Connecting…');
		await sync();
		showConnection(problem ? $('sync').textContent : 'Connected. Your CPD log is syncing.');
	});
	$('disconnect').addEventListener('click', () => {
		C = { url: '', key: '' };
		keepSheet();
		problem = '';
		fillConnection();
		showConnection('Sync is off on this device. Your log stays here, and in what was already synced.');
		showSync();
	});
	$('copy-script').addEventListener('click', async () => {
		const button = $('copy-script');
		try {
			const text = fetch('/assets/tools/2026-12/sheet-script.gs').then(r => { if (!r.ok) throw new Error(); return r.text(); });
			if (window.ClipboardItem) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': text.then(t => new Blob([t], { type: 'text/plain' })) })]);
			else await navigator.clipboard.writeText(await text);
			button.textContent = 'Copied';
		} catch (e) {
			button.textContent = 'Couldn\u2019t copy';
			open('/assets/tools/2026-12/sheet-script.gs', '_blank', 'noopener');
		}
		setTimeout(() => { button.textContent = 'Copy the script'; }, 2000);
	});

	function downloadCsv(entries, name) {
		const cell = v => /[",\n\r]/.test(String(v)) ? `"${String(v).replace(/"/g, '""')}"` : String(v);
		const lines = [cols(S.COLUMNS)].concat(entries.sort((a, b) => a.date.localeCompare(b.date)).map(S.row));
		const link = el('a', { href: URL.createObjectURL(new Blob(['\ufeff' + lines.map(r => r.map(cell).join(',')).join('\r\n')], { type: 'text/csv' })), download: name });
		link.click();
		setTimeout(() => URL.revokeObjectURL(link.href), 60000);
	}
	$('export').addEventListener('click', () => downloadCsv(list(), `cpd-activities-${today()}.csv`));

	// ── A full backup: everything, to carry between computers ──

	$('export-all').addEventListener('click', () => {
		const backup = { app: 'cpd-tracker', version: 1, exported: new Date().toISOString(), entries: D.entries, deleted: D.deleted, claims: D.claims, plans: D.plans, settings: D.settings, reqs: D.reqs, stamps: D.stamps };
		const link = el('a', { href: URL.createObjectURL(new Blob([JSON.stringify(backup, null, 1)], { type: 'application/json' })), download: `cpd-backup-${today()}.json` });
		link.click();
		setTimeout(() => URL.revokeObjectURL(link.href), 60000);
	});

	// What a backup would change here. For each thing, the newer of the two versions wins:
	// activities by when they were last changed or deleted, plans, claims and requirements by
	// year, and your details as a whole.
	function planMerge(b) {
		const m = { add: [], update: [], remove: [], plans: {}, claims: {}, reqs: {}, settings: null };
		const fields = ['date', 'end', 'title', 'org', 'location', 'lat', 'lng', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'notes'];
		const differs = (a, c) => fields.some(k => String(a[k] ?? '') !== String(c[k] ?? ''));
		const keys = new Set(Object.values(D.entries).map(key));
		for (const e of Object.values(b.entries || {})) {
			if (!e || !e.id || !/^\d{4}-\d{2}-\d{2}$/.test(e.date || '') || !R.cat(e.cat)) continue;
			const here = D.entries[e.id], gone = D.deleted[e.id];
			if (here) { if ((e.updated || '') > (here.updated || '') && differs(here, e)) m.update.push(e); }
			else if (gone && gone >= (e.updated || '')) continue;  // deleted here since
			else if (!keys.has(key(e))) m.add.push(e);
		}
		for (const [id, when] of Object.entries(b.deleted || {})) {
			const here = D.entries[id];
			if (here && (here.updated || '') <= when) m.remove.push(id);
		}
		for (const [y, p] of Object.entries(b.plans || {})) {
			const here = D.plans[y];
			if (p && (!here || (p.updated || '') > (here.updated || ''))) m.plans[y] = p;
		}
		const byYear = (kind, theirs, ours) => {
			const st = (b.stamps || {})[kind] || {};
			for (const y of new Set([...Object.keys(theirs || {}), ...Object.keys(st)])) {
				const t = st[y] || '', o = D.stamps[kind][y] || '';
				if (t > o || (!t && !o && !(y in ours) && theirs[y])) m[kind][y] = { value: (theirs || {})[y], when: t };
			}
		};
		byYear('claims', b.claims, D.claims);
		byYear('reqs', b.reqs, D.reqs);
		const s = b.settings || {}, sw = (b.stamps || {}).settings || '';
		if (sw > (D.stamps.settings || '') && JSON.stringify(s) !== JSON.stringify(D.settings)) m.settings = { value: s, when: sw };
		else if (!D.stamps.settings && !sw && ['name', 'number', 'designation', 'joined'].some(k => s[k] && !D.settings[k])) m.settings = { value: Object.assign({}, s, Object.fromEntries(Object.entries(D.settings).filter(([, v]) => v))), when: '' };
		m.deleted = b.deleted || {};
		return m;
	}
	function mergeText(m) {
		const n = (k, one, many) => k ? (k === 1 ? one : `${k} ${many}`) : '';
		const parts = [n(m.add.length, '1 new activity', 'new activities'), n(m.update.length, '1 changed activity', 'changed activities'), n(m.remove.length, '1 deleted activity', 'deleted activities'),
			Object.keys(m.plans).length ? `your CPD plan for ${Object.keys(m.plans).sort().join(', ')}` : '',
			Object.keys(m.claims).length ? `what you claimed for ${Object.keys(m.claims).sort().join(', ')}` : '',
			Object.keys(m.reqs).length ? `requirements for ${Object.keys(m.reqs).sort().join(', ')}` : '',
			m.settings ? 'your details' : ''].filter(Boolean);
		return parts.length ? parts.join(', ').replace(/, ([^,]*)$/, ' and $1') : '';
	}
	function applyMerge(m) {
		for (const e of m.add.concat(m.update)) { D.entries[e.id] = Object.assign({}, e, { credits: R.credits(e) }); queue({ type: 'save', id: e.id }, true); }
		for (const id of m.remove) { delete D.entries[id]; queue({ type: 'delete', id }, true); }
		for (const [id, when] of Object.entries(m.deleted)) if (!(D.deleted[id] >= when)) D.deleted[id] = when;
		if (Object.keys(m.plans).length) { Object.assign(D.plans, m.plans); queue({ type: 'plans' }, true); }
		for (const kind of ['claims', 'reqs']) {
			for (const [y, c] of Object.entries(m[kind])) {
				if (c.value === undefined) delete D[kind][y]; else D[kind][y] = c.value;
				D.stamps[kind][y] = c.when;
			}
			if (Object.keys(m[kind]).length) queue({ type: kind }, true);
		}
		if (m.settings) { D.settings = Object.assign({}, m.settings.value); D.stamps.settings = m.settings.when; queue({ type: 'settings' }, true); }
	}

	// ── Importing ────────────────────────────────
	// APEGS's Annual Activity Tracker (.xlsx), several at once, or a CSV of activities.

	let pending = null;
	const key = e => [e.date, String(e.title).trim().toLowerCase(), e.cat, R.round(R.credits(e))].join('|');
	async function importFiles(files) {
		files = [...files].filter(Boolean);
		if (!files.length) return;
		showImport('Reading…');
		// This tracker's own Excel file (from Save to: Excel file): merged like a full backup
		for (const f of files.filter(f => /\.xlsx$/i.test(f.name))) {
			let b = null;
			try { b = X.toBackup(await S.readXlsx(await f.arrayBuffer())); } catch (e) {}
			if (!b) continue;
			const m = planMerge(b), text = mergeText(m);
			if (!text) return showImport(`Everything in ${f.name} is already here, or older than what\u2019s here.`);
			pending = { merge: m };
			return showImport(`From ${f.name}: ${text}.`, 'Where something was changed in both places, the newer version is kept.', true);
		}
		// A full backup from this tracker: merged on its own
		const full = files.find(f => /\.json$/i.test(f.name));
		if (full) {
			let b;
			try { b = JSON.parse(await full.text()); } catch (e) { return showImport(`${full.name} isn\u2019t a backup I can read.`); }
			if (!b || b.app !== 'cpd-tracker') return showImport(`${full.name} isn\u2019t a CPD Tracker backup.`);
			const m = planMerge(b), text = mergeText(m);
			if (!text) return showImport('Everything in that backup is already here, or older than what\u2019s here.');
			pending = { merge: m };
			return showImport(`From the backup of ${niceDate(String(b.exported).slice(0, 10))}: ${text}.`, 'Where something was changed in both places, the newer version is kept.', true);
		}
		const got = { entries: [], claims: {}, opening: [], settings: {}, years: new Set(), undated: 0, bad: [] };
		for (const file of files) {
			try {
				if (/\.xlsx$/i.test(file.name)) {
					const t = S.fromTracker(await S.readXlsx(await file.arrayBuffer()));
					got.entries.push(...t.entries); got.opening.push(...t.opening); got.undated += t.undated;
					t.years.forEach(y => got.years.add(y));
					for (const [y, c] of Object.entries(t.claims)) got.claims[y] = c;
					got.settings = Object.assign({}, t.settings, got.settings);
				} else if (/\.(csv|txt|tsv)$/i.test(file.name)) {
					for (const e of fromCsv(await file.text())) { got.entries.push(e); got.years.add(R.yearOf(e)); }
				} else if (/\.xls$/i.test(file.name)) got.bad.push(`${file.name} is an older Excel file. Open it in Excel or Google Sheets and save it as .xlsx first.`);
				else got.bad.push(`${file.name} isn\u2019t a file I can import.`);
			} catch (err) { got.bad.push(`${file.name}: ${err.message || 'couldn\u2019t read it.'}`); }
		}
		// Credits banked before the tracker: only for years with nothing else logged
		const have = new Set(Object.values(D.entries).map(R.yearOf).concat([...got.years]));
		for (const o of got.opening) if (!have.has(o.year)) got.entries.push({ date: `${o.year}-12-31`, title: `Credits earned in ${o.year}, still banked going into ${o.into}`, org: 'From the APEGS tracker', cat: o.cat, kind: `carried-${o.into}`, hours: '', credits: o.credits, ethics: false, verif: '', notes: 'Carried over from the APEGS tracker\u2019s banked credits. They only count toward ' + o.into + ' and after.' });
		// Activities from this tracker's backup are matched by ID: the newer version wins.
		// Anything else is new, unless the same activity (date, title, category, credits) is already here.
		const fields = ['date', 'end', 'title', 'org', 'location', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'notes'];
		const differs = (a, b) => fields.some(k => String(a[k] ?? '') !== String(b[k] ?? ''));
		const changed = [], incoming = [];
		for (const e of got.entries) {
			const old = e.id && D.entries[e.id];
			if (!old) incoming.push(e);
			else if ((e.updated || '') > (old.updated || '') && differs(old, Object.assign({}, e, { credits: R.credits(e) }))) changed.push(e);
		}
		const existing = new Set(Object.values(D.entries).map(key)), seen = new Set();
		const fresh = incoming.filter(e => { const k = key(e); if (existing.has(k) || seen.has(k)) return false; seen.add(k); return true; });
		const dupes = got.entries.length - fresh.length - changed.length, claimYears = Object.keys(got.claims).filter(y => !D.claims[y]);
		if (!fresh.length && !changed.length && !claimYears.length) return showImport(got.bad.length ? got.bad.join(' ') : dupes ? 'Everything in that file is already here.' : 'Nothing to import was found in that file.');
		pending = { entries: fresh.concat(changed), changed: changed.length, claims: Object.fromEntries(claimYears.map(y => [y, got.claims[y]])), settings: got.settings };
		const ys = fresh.map(R.yearOf).sort();
		const parts = [];
		if (fresh.length) parts.push(`${fresh.length === 1 ? '1 activity' : fresh.length + ' activities'} (${plural(R.round(fresh.reduce((n, e) => n + R.credits(e), 0)), 'credit', 'credits')})${ys.length ? `, from ${ys[0]}${ys[ys.length - 1] !== ys[0] ? ' to ' + ys[ys.length - 1] : ''}` : ''}`);
		if (changed.length) parts.push(`newer versions of ${changed.length === 1 ? '1 activity' : changed.length + ' activities'} you have here, which will replace them`);
		if (claimYears.length) parts.push(`what you claimed online for ${claimYears.join(', ')}`);
		const more = [];
		if (dupes) more.push(`${dupes} already here${got.entries.some(e => e.id) ? ' (the same or older)' : ''}, so ${dupes === 1 ? 'it\u2019s' : 'they\u2019re'} skipped.`);
		if (got.undated) more.push(`${got.undated} had no date I could read, so ${got.undated === 1 ? 'it\u2019s' : 'they\u2019re'} dated December 31 of their year, with a note.`);
		if (got.settings.name && !D.settings.name) more.push(`Your name and member number will fill in Settings.`);
		more.push(...got.bad);
		showImport(`Found ${parts.join(', and ')}.`, more.join(' '), true);
	}

	// A CSV: this tracker's own backup, or any file with Date, Activity, Category and Hours or Credits columns
	function fromCsv(text) {
		const rows = csv(text);
		if (!rows.length) return [];
		const head = rows[0].map(h => h.trim().toLowerCase()), at = n => n.map(x => head.indexOf(x)).find(i => i >= 0) ?? -1;
		const ix = { id: at(['entry id']), updated: at(['updated']), logged: at(['logged']), lat: at(['latitude']), lng: at(['longitude']), date: at(['date', 'start date', 'start']), end: at(['end date', 'end']), title: at(['activity', 'completed activity', 'description', 'title']), org: at(['organizer', 'organiser', 'provider']), location: at(['location', 'place', 'city']), cat: at(['category']), kind: at(['kind']), hours: at(['hours', 'number of hours']), credits: at(['credits', 'number of credits earned']), ethics: at(['ethics']), verif: at(['verification', 'proof']), notes: at(['notes']) };
		if (ix.date < 0 || ix.title < 0 || ix.cat < 0) throw new Error('The first row needs column names, with at least Date, Activity and Category. The Guide shows how.');
		const out = [];
		for (const r of rows.slice(1)) {
			const g = k => ix[k] < 0 ? '' : (r[ix[k]] || '').trim();
			const date = S.toDate(g('date')), cat = R.catFrom(g('cat'));
			if (!date || !cat || !g('title')) continue;
			const kind = cat === 'technical' ? (S.kindFrom(g('kind')) || '') : '';
			const hours = R.num(g('hours')), credits = R.num(g('credits'));
			if (!(hours > 0) && !(credits > 0) && !(kind && !R.kind(kind).perHour)) continue;
			// From this tracker's own backup: its ID and when it was last changed, so it merges instead of doubling up
			const own = {};
			if (g('id')) own.id = g('id');
			if (g('updated')) own.updated = g('updated');
			if (g('logged')) own.logged = g('logged');
			const la = R.num(g('lat')), lo = R.num(g('lng'));
			if (g('location') && la !== '' && lo !== '' && Math.abs(la) <= 90 && Math.abs(lo) <= 180) Object.assign(own, { lat: la, lng: lo });
			out.push({ ...own, date, end: S.toDate(g('end')) || '', title: g('title'), org: g('org'), location: g('location'), cat, kind, hours: cat === 'technical' && kind && !R.kind(kind).perHour ? (hours || '') : (hours || credits), credits: credits || hours, ethics: /^(yes|y|true|1|x)$/i.test(g('ethics')), verif: g('verif'), notes: g('notes') });
		}
		return out;
	}
	function csv(text) {
		text = text.replace(/^\ufeff/, '');
		const first = text.split(/\r?\n/, 1)[0], count = ch => first.split(ch).length;
		const sep = [',', ';', '\t'].reduce((a, b) => count(b) > count(a) ? b : a);
		const rows = []; let row = [], cell = '', quoted = false;
		for (let i = 0; i < text.length; i++) {
			const c = text[i];
			if (quoted) { if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; } else if (c === '"') quoted = false; else cell += c; }
			else if (c === '"' && cell === '') quoted = true;
			else if (c === sep) { row.push(cell); cell = ''; }
			else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
			else cell += c;
		}
		if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
		return rows.filter(r => r.some(c => c.trim() !== ''));
	}

	function showImport(text, more, ask) {
		$('import-text').textContent = text;
		$('import-more').textContent = more || '';
		$('import-go').hidden = !ask;
		$('import-cancel').textContent = ask ? 'Cancel' : 'Done';
		if (!ask) pending = null;
		if (!$('importer').open) $('importer').showModal();
	}
	$('import-go').addEventListener('click', () => {
		if (!pending) return;
		if (pending.merge) {
			const text = mergeText(pending.merge);
			applyMerge(pending.merge);
			pending = null;
			keep();
			showImport(`Brought in ${text}.`, connected() ? 'It\u2019s syncing now.' : '');
			renderAll();
			if ($('set-name')) fillDetails();
			sync();
			return;
		}
		const now = new Date().toISOString();
		for (const e of pending.entries) {
			const entry = Object.assign({ id: uuid(), end: '', logged: now, updated: now }, e);
			entry.credits = R.credits(entry);
			D.entries[entry.id] = entry;
			queue({ type: 'save', id: entry.id }, true);
		}
		const claimYears = Object.keys(pending.claims);
		for (const y of claimYears) D.claims[y] = pending.claims[y];
		if (claimYears.length) queue({ type: 'claims' }, true);
		if (pending.settings.name && !D.settings.name) { D.settings = Object.assign({}, pending.settings, D.settings, { name: pending.settings.name, number: D.settings.number || pending.settings.number || '' }); queue({ type: 'settings' }, true); }
		const n = pending.entries.length - pending.changed, u = pending.changed;
		pending = null;
		keep();
		showImport(`Imported ${[n ? (n === 1 ? '1 new activity' : n + ' new activities') : '', u ? `${u} updated` : ''].filter(Boolean).join(' and ')}${claimYears.length ? `, and your claims for ${claimYears.join(', ')}` : ''}.`, (connected() ? 'They\u2019re syncing now. ' : '') + 'Check each year under Reporting, and set the date you joined APEGS under User if you haven\u2019t.');
		renderAll();
		sync();
	});
	$('import-cancel').addEventListener('click', () => { pending = null; $('importer').close(); });
	$('import-pick').addEventListener('click', () => $('import-file').click());
	$('import-file').addEventListener('change', () => { importFiles($('import-file').files); $('import-file').value = ''; });

	// Dropping files anywhere on the page
	let drags = 0;
	const hasFile = e => [...(e.dataTransfer && e.dataTransfer.types || [])].includes('Files');
	addEventListener('dragenter', e => { if (!hasFile(e)) return; e.preventDefault(); drags++; document.querySelectorAll('dialog[open]').forEach(d => d.close()); $('drop').hidden = false; });
	addEventListener('dragover', e => { if (hasFile(e)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } });
	addEventListener('dragleave', e => { if (!hasFile(e)) return; if (--drags <= 0) { drags = 0; $('drop').hidden = true; } });
	addEventListener('drop', e => { if (!hasFile(e)) return; e.preventDefault(); drags = 0; $('drop').hidden = true; importFiles(e.dataTransfer.files); });

	// ── Starting up ──────────────────────────────

	function renderAll() {
		$('print-sheet').replaceChildren();
		if ($('user').open && !editingDetails) fillDetails();
		renderYearSelect();
		if (view() === 'log') renderLogSummary();
		if (view() === 'history') renderHistory();
		if (view() === 'years') renderYears();
	}
	$('date').max = $('end').max = '9999-12-31';  // future dates are fine for planned courses; the year view counts by date
	clearForm();
	showView();  // the tab you were on, if the page was refreshed
	showSync();
	if (fileMode()) startFile(); else sync();
	addEventListener('online', sync);
	document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - D.lastSync > 60000) sync(); });
})();
