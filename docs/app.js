(function () {
	const $ = id => document.getElementById(id);
	const STORAGE_KEY = 'cpd-tracker', CONNECTION_KEY = 'cpd-sheet';
	const today = () => new Date().toLocaleDateString('en-CA');
	const thisYear = () => Number(today().slice(0, 4));
	const niceDate = d => new Date(d + 'T12:00').toLocaleDateString('en-CA', { month: 'short', day: 'numeric', year: 'numeric' });
	const uuid = () => crypto.randomUUID ? crypto.randomUUID() : [...crypto.getRandomValues(new Uint8Array(16))].map(b => b.toString(16).padStart(2, '0')).join('');
	const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids.filter(k => k !== null && k !== undefined && k !== false)); return e; };
	const growToFit = box => { box.style.height = 'auto'; box.style.height = box.scrollHeight + 4 + 'px'; };
	const fmt = Rules.format;
	// Credits always show one decimal place (8.0, 0.3)
	const oneDecimal = n => Rules.round(n || 0).toFixed(1), credits = n => `${oneDecimal(n)} credits`;
	// Hours too; and on the progress bars, what's earned shows a decimal only when it has one (11.6, 12)
	const formatHours = n => Rules.round(n || 0).toFixed(1), formatShort = n => Number.isInteger(Rules.round(n || 0)) ? fmt(n) : Rules.round(n).toFixed(1);
	const isLink = s => /^https?:\/\/\S+$/i.test(String(s).trim());
	// A link as typed: drive.google.com/… gets its https://; anything that isn't a web address is dropped
	const linkFrom = s => { s = String(s || '').trim(); if (!s) return ''; if (!/^[a-z]+:\/\//i.test(s) && /^[\w-]+(\.[\w-]+)+/.test(s)) s = 'https://' + s; return isLink(s) ? s : ''; };
	// Where the evidence is: its own link, or evidence that is itself a link
	const evidenceLink = e => e.link || (isLink(e.verif || '') ? String(e.verif).trim() : '');
	const shortLink = u => u.replace(/^https?:\/\//, '').slice(0, 60);

	// ── What's kept on this device ───────────────

	let data;
	try { data = JSON.parse(localStorage.getItem(STORAGE_KEY)); } catch (e) {}
	data = Object.assign({ entries: {}, claims: {}, plans: {}, settings: {}, reqs: {}, queue: [], lastSync: 0 }, data || {});
	// What's saved has a version. When its shape changes, raise DATA_VERSION and upgrade older
	// data here, one version at a time (if (data.v < 2) { …; data.v = 2; }), so nothing saved is lost.
	const DATA_VERSION = 1;
	if (!(data.v >= 1)) data.v = 1;  // saved before versions were added
	if (data.v > DATA_VERSION) console.warn('Saved by a newer version of this tool; it may not all show here.');
	// When settings, each year's claim and requirements last changed, and activities deleted:
	// a full backup carries these, so the newer of two computers' versions wins
	data.stamps = Object.assign({ settings: '', claims: {}, reqs: {} }, data.stamps || {});
	data.deleted = data.deleted || {};
	const stamp = (kind, y) => { const now = new Date().toISOString(); if (y === undefined) data.stamps[kind] = now; else data.stamps[kind][y] = now; };
	let connection = { url: '', key: '' };
	try { connection = Object.assign(connection, JSON.parse(localStorage.getItem(CONNECTION_KEY))); } catch (e) {}
	const keep = () => { try { localStorage.setItem(STORAGE_KEY, JSON.stringify(data)); return true; } catch (e) { say('This device is out of room, so this wasn\u2019t saved.'); return false; } };
	const keepConnection = () => { try { localStorage.setItem(CONNECTION_KEY, JSON.stringify(connection)); } catch (e) {} };
	// Activities save one by one; claims, plans, settings and requirements are each saved as a whole
	const queue = (op, later) => syncer.queue(op, later);  // waits for the next save or sync (sync.js)
	const list = () => Object.values(data.entries).sort((a, b) => b.date.localeCompare(a.date) || (b.updated || '').localeCompare(a.updated || ''));

	// ── Saving and syncing ───────────────────────
	// The shared sync.js: a Google Sheet, an Excel file or a JSON file on this computer. This says how
	// changes become rows (changeToRows) and how what comes back is merged in (apply).

	const columnNames = c => c.map(x => x[0]), formats = c => c.map(x => x[1]);
	function changeToRows(op) {
		if (op.type === 'save') return data.entries[op.id] && { action: 'save', table: Sheet.ACTIVITIES, headers: columnNames(Sheet.COLUMNS), formats: formats(Sheet.COLUMNS), rows: [Sheet.row(data.entries[op.id])] };
		if (op.type === 'delete') return { action: 'delete', table: Sheet.ACTIVITIES, id: 'Entry ID', ids: [op.id] };
		if (op.type === 'claims') return { action: 'replace', table: Sheet.CLAIMS, headers: columnNames(Sheet.CLAIM_COLUMNS), formats: formats(Sheet.CLAIM_COLUMNS), rows: Sheet.claimRows(data.claims) };
		if (op.type === 'plans') return { action: 'replace', table: Sheet.PLANS, headers: columnNames(Sheet.PLAN_COLUMNS), formats: formats(Sheet.PLAN_COLUMNS), rows: Sheet.planRows(data.plans) };
		if (op.type === 'settings') return { action: 'replace', table: Sheet.SETTINGS, headers: columnNames(Sheet.SETTING_COLUMNS), formats: formats(Sheet.SETTING_COLUMNS), rows: Sheet.settingRows(data.settings) };
		if (op.type === 'reqs') return { action: 'replace', table: Sheet.REQUIREMENTS, headers: columnNames(Sheet.REQUIREMENT_COLUMNS), formats: formats(Sheet.REQUIREMENT_COLUMNS), rows: Sheet.requirementRows(data.reqs) };
	}

	// Before this used the shared layer, Excel was chosen with data.store: carry that over once
	try { if (data.store === 'file' && !localStorage.getItem('sync-store:' + STORAGE_KEY)) localStorage.setItem('sync-store:' + STORAGE_KEY, 'file:xlsx'); } catch (e) {}
	delete data.store;
	const syncer = ToolSync({
		tool: STORAGE_KEY, name: 'CPD Tracker',
		data: () => data, keep,
		conn: { get: () => connection },
		toOps: changeToRows,
		pull: () => [Sheet.ACTIVITIES, Sheet.CLAIMS, Sheet.PLANS, Sheet.SETTINGS, Sheet.REQUIREMENTS],
		apply(tables, options) {
			const t = tables, waiting = type => data.queue.some(op => op.type === type);
			const fresh = Sheet.entriesFrom(t[Sheet.ACTIVITIES]);
			for (const op of data.queue) {
				if (op.type === 'save' && data.entries[op.id]) fresh[op.id] = data.entries[op.id];
				if (op.type === 'delete') delete fresh[op.id];
			}
			// After saving to an Excel file, or a new connection: anything newer here goes up, nothing is lost
			const merging = options.merging;
			if (merging) {
				for (const e of Object.values(data.entries)) if (!fresh[e.id] || (e.updated || '') > (fresh[e.id].updated || '')) { fresh[e.id] = e; queue({ type: 'save', id: e.id }, true); }
				for (const [id, when] of Object.entries(data.deleted)) if (fresh[id] && when > (fresh[id].updated || '')) { delete fresh[id]; queue({ type: 'delete', id }, true); }
			}
			data.entries = fresh;
			// A new Sheet gets what's on this device; otherwise the Sheet's copy wins
			const take = (type, table, from, key) => {
				const received = t[table] && t[table].rows && t[table].rows.length ? from(t[table]) : null;
				if (waiting(type)) return;
				if (received && merging) {
					const mine = data[key];
					let more = false;
					for (const [k, v] of Object.entries(mine)) {
						const newer = key === 'plans' ? !received[k] || (v.updated || '') > (received[k].updated || '') : key === 'settings' ? !received[k] && v : !(k in received);
						if (newer) { received[k] = v; more = true; }
					}
					if (more) queue({ type }, true);
				}
				if (received) data[key] = received;
				else if (Object.keys(data[key]).length) queue({ type }, true);
			};
			take('claims', Sheet.CLAIMS, Sheet.claimsFrom, 'claims');
			take('plans', Sheet.PLANS, Sheet.plansFrom, 'plans');
			take('settings', Sheet.SETTINGS, Sheet.settingsFrom, 'settings');
			take('reqs', Sheet.REQUIREMENTS, Sheet.requirementsFrom, 'reqs');
		},
		// A new place gets what's on this device, and anything newer on either side is kept
		onSwitch: () => { data.mergeNext = true; keep(); },
		render: () => renderAll(),
		shown: () => showNudge(),
		formats: {
			// Excel saves everything at once: before each save it reads the file and merges in what's newer
			xlsx: {
				label: 'Excel', what: 'Excel workbook', ext: '.xlsx', type: Workbook.TYPE,
				about: 'Saved after every change, with every year in it and the same tabs as the Google Sheet. Before each save the tracker reads the file and keeps anything in it, so earlier years are never lost. To move it to your Google Sheet, import this file on a computer that saves to the Sheet.',
				read: async buf => Workbook.toBackup(await Sheet.readXlsx(buf)),
				merge(b, name) {
					const m = planImport(b), text = mergeText(m);
					if (text) { applyImport(m); keep(); renderAll(); say(`Brought in from ${name}: ${text}.`); }
				},
				write: () => Workbook.fromData(data),
			},
			json: { label: 'JSON file' },
		},
		recallFile: f => f === 'xlsx' ? Workbook.recall() : null,  // the Excel file chosen before
	});
	const connected = () => syncer.connected();  // to a Sheet, or a file
	const sync = () => syncer.run();
	const showSync = () => syncer.show();

	// ── Working out each year ────────────────────

	const firstYear = () => {
		const ys = Object.values(data.entries).map(Rules.yearOf).concat(Object.keys(data.claims).map(Number));
		const joined = /^\d{4}/.test(data.settings.joined || '') ? Number(data.settings.joined.slice(0, 4)) : 0;
		return Math.min(joined || thisYear(), ...ys, thisYear());
	};
	const lastYear = () => Math.max(thisYear() + 1, ...Object.values(data.entries).map(Rules.yearOf));  // next year is always there, to plan ahead
	const ledger = () => Rules.ledger(Object.values(data.entries), data.settings, data.reqs, data.claims, lastYear());

	// ── Views ────────────────────────────────────

	const view = () => document.querySelector('[name=view]:checked').value;
	function showView() {
		for (const v of ['log', 'history', 'years']) $('view-' + v).hidden = view() !== v;
		renderAll();
	}
	function showTab(v) { document.querySelector(`[name=view][value=${v}]`).checked = true; showView(); }
	document.querySelectorAll('[name=view]').forEach(r => r.addEventListener('change', () => { backTo = null; if (!editing) $('cancel-edit').hidden = true; showClear(); showView(); }));  // tapping a tab yourself: no going back afterwards

	// One year for the whole page: the summary beside Log, Activities and Years all show it
	let showYear = thisYear();
	function renderYearSelect() {
		const all = ledger(), first = firstYear(), last = lastYear();
		if (showYear < first || showYear > last) showYear = thisYear();
		const done = y => { const L = all[y]; return L && L.req.member && Object.values(L.met).every(Boolean); };
		$('year').replaceChildren(...Array.from({ length: last - first + 1 }, (_, i) => last - i).map(y => el('option', { value: y, textContent: y + (done(y) ? ' \u2713' : ''), selected: y === showYear })));
	}
	try { const y = Number(sessionStorage.getItem('cpd-year')); if (y) showYear = y; } catch (e) {}  // the year, after a refresh (remember.js does the tab)
	function pickYear(y) { try { sessionStorage.setItem('cpd-year', y); } catch (e) {} showYear = y; draftClaim = null; editingPlan = false; allYears = false; shownCount = 50; renderAll(); }
	$('year').addEventListener('change', () => pickYear(Number($('year').value)));

	// ── Log an activity ──────────────────────────

	let editing = null;
	// Messages pop up at the bottom for a few seconds, longer if there's more to read; a deletion offers Undo.
	let toastTimer;
	function say(text, undo) {
		if (!text) return;  // nothing to say: let any message finish on its own
		const toast = $('toast');
		clearTimeout(toastTimer);
		$('toast-text').textContent = text;
		$('toast-undo').hidden = !undo;
		toast.classList.toggle('danger', !!undo);  // a deletion: red, with Undo
		$('toast-undo').onclick = () => { hide(); undo(); };
		// An open pop-up blocks taps outside it, so the toast goes inside the top one (or back under the page)
		const host = [...document.querySelectorAll('dialog[open]')].pop() || $('toast-home');
		if (toast.parentElement !== host) { toast.classList.remove('show'); host.append(toast); }
		requestAnimationFrame(() => requestAnimationFrame(() => toast.classList.add('show')));
		const hide = () => toast.classList.remove('show');
		toastTimer = setTimeout(hide, Math.min(8000, (undo ? 6000 : 3000) + text.length * 30));
	}
	const pickedCategory = () => (document.querySelector('[name=category]:checked') || {}).value || '';

	$('category-choices').replaceChildren(...Rules.CATS.map(c => el('label', {}, el('input', { type: 'radio', name: 'category', value: c.id }), el('span', { textContent: c.short }))));
	$('kind').replaceChildren(el('option', { value: '', textContent: 'What kind?' }), ...Rules.KINDS.map(k => el('option', { value: k.id, textContent: k.perHour ? `${k.name} (1 per hour)` : `${k.name} (${k.credits}${k.cap ? `, at most ${k.cap} a year` : ''})` })));

	// The form shows what fits the category: hours, or the kind of publication; ethics only for verifiable ones
	function showForm() {
		const category = Rules.category(pickedCategory()), kind = Rules.kind($('kind').value);
		$('category-hint').textContent = category ? `${category.verifiable ? 'Verifiable. ' : 'Not verifiable. '}${category.hint}` : 'Pick the category that fits. The Guide explains each one.';
		$('kind-box').hidden = !category || category.id !== 'technical';
		const fixed = category && category.id === 'technical' && kind && !kind.perHour;
		$('hours-label').textContent = fixed ? 'Hours (optional)' : 'Hours';
		$('ethics-box').hidden = !category || !category.verifiable;
		if (category && !category.verifiable) $('ethics').checked = false;
		$('evidence-label').firstChild.textContent = category && !category.verifiable ? 'Notes on evidence ' : 'Evidence of completion ';
		const e = formEntry();
		$('credits-line').textContent = category ? (Rules.credits(e) ? `${credits(Rules.credits(e))}${fixed ? ` for a ${kind.name.toLowerCase()}` : ''}${kind && kind.cap ? `, at most ${kind.cap} a year` : ''}.` : (category.id === 'technical' && !kind ? 'Pick what kind, for its credits.' : 'Fill in the hours for its credits.')) : '';
	}
	const formEntry = () => ({ cat: pickedCategory(), kind: pickedCategory() === 'technical' ? $('kind').value : '', hours: Rules.toNumber($('hours').value), credits: Rules.toNumber($('hours').value) });
	document.querySelectorAll('[name=category]').forEach(r => r.addEventListener('change', showForm));
	for (const id of ['kind', 'hours']) $(id).addEventListener('input', showForm);
	$('notes').addEventListener('input', () => growToFit($('notes')));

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
	// The place: its name shows every activity there; the pin opens a map, when there's one to show
	function placeLine(entry) {
		if (!entry.location) return null;
		const online = /^(online|virtual|remote|web|zoom|teams|webinar)\b/i.test(entry.location.trim()), mark = online ? '\u{1F4BB}' : '\u{1F4CD}';
		const p = el('p', { className: 'small muted place' });
		if (entry.lat !== '' && entry.lat !== undefined && entry.lng !== '' && entry.lng !== undefined) {
			const href = apple ? `https://maps.apple.com/?ll=${entry.lat},${entry.lng}&q=${encodeURIComponent(entry.location)}` : `https://www.google.com/maps/search/?api=1&query=${entry.lat},${entry.lng}`;
			p.append(el('a', { href, target: '_blank', rel: 'noopener', className: 'pin-map', title: 'Open in a map', 'aria-label': `${entry.location} on a map`, textContent: mark }));
		} else p.append(mark);
		p.append(' ', filterLink(entry.location, () => filterBy(entry.location)));
		return p;
	}
	// Tapping an organizer, place or category shows just those activities
	const filterLink = (text, showTab, className = 'filter-link') => el('button', { type: 'button', className, textContent: text, title: `Show only ${text}`, onclick: showTab });
	function filterBy(words, cat) {
		$('search').value = words || '';
		$('filter-category').value = cat || '';
		shownCount = 50;
		renderHistory();
		$('found').scrollIntoView({ block: 'nearest' });
	}


	function clearForm(keepDate) {
		editing = null;
		if (!keepDate) $('date').value = today();
		for (const id of ['end-date', 'title', 'organizer', 'location', 'hours', 'evidence', 'evidence-link', 'notes']) $(id).value = '';
		lat = lng = '';
		$('locate-status').textContent = '';
		$('kind').value = '';
		$('ethics').checked = false;
		document.querySelectorAll('[name=category]').forEach(r => { r.checked = false; });
		$('save').textContent = 'Add activity';
		$('cancel-edit').hidden = $('delete-row').hidden = true;
		$('editing').hidden = true;
		growToFit($('notes'));
		showForm();
		showClear();
	}
	// Clear: only for a new activity started here in Log, once something's been filled in
	const typed = () => ['end-date', 'title', 'organizer', 'location', 'hours', 'evidence', 'evidence-link', 'notes'].some(id => $(id).value.trim()) || $('ethics').checked || !!document.querySelector('[name=category]:checked');
	function showClear() { $('clear-form').hidden = !!editing || !!backTo || !typed(); }
	$('view-log').addEventListener('input', () => showClear());
	$('view-log').addEventListener('change', () => showClear());
	$('clear-form').addEventListener('click', () => { $('clear-dialog').showModal(); $('clear-cancel').focus(); });
	$('clear-cancel').addEventListener('click', () => $('clear-dialog').close());
	$('clear-confirm').addEventListener('click', () => { $('clear-dialog').close(); clearForm(); $('title').focus(); });
	// Editing or adding from Activities: back to the same place there afterwards
	let backTo = null;
	const fromActivities = () => { if (view() === 'history') backTo = { y: scrollY }; };
	function goBack(id) {
		if (!backTo) return false;
		const y = backTo.y;
		backTo = null;
		showTab('history');
		requestAnimationFrame(() => {
			scrollTo(0, y);
			const row = id && document.querySelector(`#view-history [data-id="${id}"]`);
			if (row) { row.classList.remove('flash'); void row.offsetWidth; row.classList.add('flash'); if (row.getBoundingClientRect().bottom > innerHeight || row.getBoundingClientRect().top < 0) row.scrollIntoView({ block: 'center' }); }
		});
		return true;
	}
	function edit(id) {
		const entry = data.entries[id];
		if (!entry) return;
		fromActivities();
		showTab('log');
		editing = id;
		$('date').value = entry.date; $('end-date').value = entry.end || ''; $('title').value = entry.title; $('organizer').value = entry.org || '';
		$('location').value = entry.location || ''; lat = entry.lat ?? ''; lng = entry.lng ?? ''; $('locate-status').textContent = '';
		document.querySelectorAll('[name=category]').forEach(r => { r.checked = r.value === entry.cat; });
		$('kind').value = entry.kind || '';
		$('hours').value = Rules.carriedFor(entry) ? entry.credits : entry.hours === '' || entry.hours === undefined ? (entry.cat === 'technical' && !entry.kind ? entry.credits || '' : '') : entry.hours;
		$('ethics').checked = !!entry.ethics; $('evidence').value = entry.verif || ''; $('evidence-link').value = entry.link || ''; $('notes').value = entry.notes || '';
		$('save').textContent = 'Save changes';
		$('cancel-edit').hidden = $('delete-row').hidden = false;
		$('editing').hidden = false;
		$('editing-name').textContent = `Editing ${entry.title}.`;
		showClear();
		say('');
		requestAnimationFrame(() => growToFit($('notes')));
		showForm();
		scrollTo({ top: 0, behavior: 'smooth' });
	}

	$('save').addEventListener('click', () => {
		const date = $('date').value, end = $('end-date').value, title = $('title').value.trim(), category = pickedCategory(), hours = Rules.toNumber($('hours').value);
		const k = Rules.kind($('kind').value), fixed = category === 'technical' && k && !k.perHour;
		if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return say('Pick the date it happened.');
		if (end && end < date) return say('The end date is before the start.');
		if (!title) { $('title').focus(); return say('Describe the activity, like "APEGS Ethics Module 2: Conflict of Interest".'); }
		if (!category) return say('Pick a category.');
		const carried = editing && Rules.carriedFor(data.entries[editing]);
		if (category === 'technical' && !k && !carried && !(editing && data.entries[editing].cat === 'technical' && !data.entries[editing].kind)) return say('Pick what kind of publication, patent or code work it is.');
		if (!fixed && !carried && !(hours > 0)) { $('hours').focus(); return say('Fill in the hours. One hour is one credit.'); }
		const before = editing && data.entries[editing], now = new Date().toISOString();
		const entry = {
			id: editing || uuid(), date, end, title, org: $('organizer').value.trim(),
			...(() => { const place = $('location').value.trim().replace(/\s+/g, ' '); return { location: place, lat: place ? lat : '', lng: place ? lng : '' }; })(), cat: category, kind: category === 'technical' ? (k ? k.id : '') : '',
			hours: hours > 0 ? hours : '', credits: '', ethics: Rules.category(category).verifiable && $('ethics').checked,
			verif: $('evidence').value.trim(), link: linkFrom($('evidence-link').value), notes: $('notes').value.trim(), logged: before ? before.logged : now, updated: now,
		};
		if (category === 'technical' && !k && before) entry.credits = before.credits;  // imported, kind unknown: keep its credits
		if (before && Rules.carriedFor(before)) { entry.kind = before.kind; entry.credits = hours > 0 ? hours : before.credits; entry.hours = ''; }
		entry.credits = Rules.credits(entry);
		const same = (a, b) => ['date', 'end', 'title', 'org', 'location', 'lat', 'lng', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'link', 'notes'].every(k => String(a[k] ?? '') === String(b[k] ?? ''));
		if (before && same(before, entry)) { clearForm(true); goBack(entry.id); return; }  // nothing changed
		data.entries[entry.id] = entry;
		queue({ type: 'save', id: entry.id });
		const joined = data.settings.joined;
		say((before ? 'Changes saved.' : `Added: ${credits(entry.credits)} of ${Rules.category(category).short.toLowerCase()} in ${Rules.yearOf(entry)}.`) + (joined && date < joined ? ' It\u2019s before you joined APEGS, so it won\u2019t count.' : ''));
		clearForm(true);
		renderYearSelect();
		renderLogSummary();
		sync();
		goBack(entry.id);
	});
	$('cancel-edit').addEventListener('click', () => { clearForm(); say(''); goBack(); });
	// Ctrl+Enter (Cmd+Enter on a Mac) anywhere in the form adds or saves the activity
	$('view-log').addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && !e.target.closest('.iso-cal')) { e.preventDefault(); $('save').click(); } });
	$('delete').addEventListener('click', () => {
		const e = data.entries[editing];
		if (!e) return;
		askDelete(e, () => { clearForm(); goBack(); removeEntry(e); });
	});
	// Ask first: what it is, and that it can be undone for a few seconds
	let onDelete = null;
	function askDelete(e, then) {
		onDelete = then;
		$('delete-what').replaceChildren(el('b', { textContent: e.title }), el('br'), `${e.date} \u00b7 ${Rules.category(e.cat).short} \u00b7 ${credits(Rules.credits(e))}`);
		$('delete-dialog').showModal();
		$('delete-cancel').focus();
	}
	$('delete-confirm').addEventListener('click', () => { $('delete-dialog').close(); const f = onDelete; onDelete = null; if (f) f(); });
	$('delete-cancel').addEventListener('click', () => { onDelete = null; $('delete-dialog').close(); });
	function removeEntry(entry) {
		delete data.entries[entry.id];
		data.deleted[entry.id] = new Date().toISOString();
		queue({ type: 'delete', id: entry.id });
		renderAll();
		sync();
		say(`Deleted \u201c${entry.title}\u201d.`, () => {
			delete data.deleted[entry.id];
			data.entries[entry.id] = entry;
			queue({ type: 'save', id: entry.id });
			renderAll();
			sync();
			say('It\u2019s back.');
		});
	}

	// A line under the form: where this year stands
	const adjustButton = () => el('button', { type: 'button', className: 'adjust', textContent: 'Adjust annual requirements', onclick: () => openRequirement(showYear) });
	function renderLogSummary() {
		const y = showYear, L = ledger()[y];
		if (!L || !L.req.member) { $('log-summary').replaceChildren(); return; }
		$('log-summary').replaceChildren(el('p', { className: 'label', textContent: `Progress in ${y}` }), el('div', { className: 'log-box' }, meters(L, true)), adjustButton());  // the button sits under the box, not in it
	}

	// ── History ──────────────────────────────────

	let shownCount = 50, allYears = false;
	function renderFilters() {
		$('search').placeholder = allYears ? 'Search every year' : `Search ${showYear}`;
		if (!$('filter-category').options.length) $('filter-category').replaceChildren(el('option', { value: '', textContent: 'Any category' }), el('option', { value: 'verifiable', textContent: 'Any verifiable' }), ...Rules.CATS.map(c => el('option', { value: c.id, textContent: c.short })), el('option', { value: 'ethics', textContent: 'Ethics' }), el('option', { value: 'noproof', textContent: 'Verifiable, missing evidence' }));
	}
	function matches() {
		const words = $('search').value.toLowerCase().split(/\s+/).filter(Boolean), y = allYears ? '' : String(showYear), c = $('filter-category').value;
		return list().filter(e => {
			if (y && String(Rules.yearOf(e)) !== y) return false;
			const cc = Rules.category(e.cat);
			if (c === 'verifiable' && !cc.verifiable) return false;
			if (c === 'ethics' && !e.ethics) return false;
			if (c === 'noproof' && (!cc.verifiable || e.verif || e.link)) return false;
			if (c && !['verifiable', 'ethics', 'noproof'].includes(c) && e.cat !== c) return false;
			const hay = [e.title, e.org, e.location || '', e.verif, e.notes, cc.name].join(' ').toLowerCase();
			return words.every(w => hay.includes(w));
		});
	}
	function entryCard(entry) {
		const category = Rules.category(entry.cat), kind = Rules.kind(entry.kind);
		const editButton = el('button', { type: 'button', className: 'icon-btn', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M4 20h4L19 9a2.8 2.8 0 0 0-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg>' });
		editButton.setAttribute('aria-label', `Edit ${entry.title}`);
		editButton.addEventListener('click', () => edit(entry.id));
		// The evidence, opening its link in a new tab when there is one
		const url = evidenceLink(entry), words = entry.verif && !isLink(entry.verif) ? entry.verif : url ? shortLink(url) : '';
		const proof = words ? el('p', { className: 'small' }, el('span', { className: 'muted', textContent: 'Evidence: ' }), url ? el('a', { href: url, target: '_blank', rel: 'noopener noreferrer', textContent: words }) : words) : (category.verifiable ? el('p', { className: 'small muted', textContent: 'No evidence noted yet.' }) : null);
		const card = el('article', { className: 'activity' },
			el('div', { className: 'activity-head' },
				el('div', {}, el('span', { className: 'muted', textContent: niceDate(entry.date) + (entry.end && entry.end !== entry.date ? ` to ${niceDate(entry.end)}` : '') }), filterLink(category.short, () => filterBy('', category.id), 'tag' + (category.verifiable ? ' verifiable' : '')), entry.ethics ? filterLink('Ethics', () => filterBy('', 'ethics'), 'tag ethics') : null),
				editButton),
			el('b', { className: 'activity-title' }, noEvidence(entry) ? missingMark() : null, entry.title),
			el('p', { className: 'small' }, ...(entry.org ? [filterLink(entry.org, () => filterBy(entry.org)), ' · '] : []), [Rules.carriedFor(entry) ? `Banked going into ${Rules.carriedFor(entry)}` : kind ? kind.name : '', `${credits(Rules.credits(entry))}${entry.hours && !(kind && !kind.perHour) ? '' : (entry.hours ? ` · ${formatHours(entry.hours)} h` : '')}`].filter(Boolean).join(' · ')),
			placeLine(entry),
			proof,
			entry.notes ? el('p', { className: 'small notes', textContent: entry.notes }) : null);
		card.dataset.id = entry.id;
		return card;
	}
	$('add-activity').addEventListener('click', () => {
		fromActivities();
		clearForm();
		$('cancel-edit').hidden = false;  // back to Activities without adding
		showClear();
		showTab('log');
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
		const found = matches(), shown = found.slice(0, shownCount), rows = [];
		const searching = !!$('search').value.trim(), filtering = searching || $('filter-category').value;
		const clear = el('button', { type: 'button', className: 'clear-filter', textContent: 'Clear filter', onclick: () => filterBy('', '') });
		$('found').replaceChildren(...(filtering || allYears ? [`${found.length === 1 ? '1 activity' : found.length + ' activities'}, ${credits(Rules.round(found.reduce((n, e) => n + Rules.credits(e), 0)))}${allYears ? ', every year' : ''}. `, filtering ? clear : ''] : []));
		let year = 0;
		for (const e of shown) {
			if (Rules.yearOf(e) !== year) {
				year = Rules.yearOf(e);
				const inYear = found.filter(x => Rules.yearOf(x) === year);
				rows.push(el('h2', { className: 'year-name' }, String(year), el('span', { className: 'muted', textContent: ` ${credits(Rules.round(inYear.reduce((n, x) => n + Rules.credits(x), 0)))}` })));
			}
			rows.push(entryCard(e));
		}
		$('history').replaceChildren(...(rows.length ? rows : [el('p', { className: 'muted', textContent: !Object.keys(data.entries).length ? 'Nothing logged yet. Add an activity, or import your APEGS tracker in Settings.' : filtering ? 'Nothing matches.' : `Nothing logged in ${showYear}.` })]));
		$('more-history').hidden = found.length <= shownCount;
	}
	let searchTimer;
	$('search').addEventListener('input', () => { clearTimeout(searchTimer); searchTimer = setTimeout(() => { shownCount = 50; renderHistory(); }, 150); });
	$('filter-category').addEventListener('change', () => { shownCount = 50; renderHistory(); });
	$('more-history').addEventListener('click', () => { shownCount += 50; renderHistory(); });

	// ── Activities as a table, laid out like APEGS's Annual Activity Tracker ──
	// One table per category for the year, in date order, with totals. To change one, use the pencil.

	const ICON_EDIT = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9a2.8 2.8 0 0 0-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg>';
	const ICON_BIN = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/></svg>';
	const noEvidence = e => Rules.category(e.cat).verifiable && !String(e.verif || '').trim() && !e.link && !Rules.carriedFor(e);
	const missingMark = () => { const m = el('span', { className: 'missing-evidence', textContent: '!', title: 'No evidence noted yet' }); m.setAttribute('role', 'img'); m.setAttribute('aria-label', 'No evidence noted yet'); return m; };
	function renderTable() {
		const year = showYear, items = Object.values(data.entries).filter(e => Rules.yearOf(e) === year).sort((a, b) => a.date.localeCompare(b.date) || (a.logged || '').localeCompare(b.logged || ''));
		const s = {}, add = (k, n) => { s[k] = Rules.round((s[k] || 0) + n); };
		for (const e of items) {
			const c = Rules.category(e.cat), oneDecimal = Rules.credits(e), h = Rules.toNumber(e.hours) || 0;
			add(e.cat + ':count', 1); add(e.cat + ':credits', oneDecimal); add(e.cat + ':hours', h); add('all:count', 1); add('all:credits', oneDecimal);
			if (c.verifiable) { add('ver:count', 1); add('ver:credits', oneDecimal); }
			if (e.ethics && c.verifiable) { add('eth:count', 1); add('eth:hours', h || oneDecimal); }
		}
		const n = k => (k.endsWith(':credits') ? oneDecimal : formatHours)(s[k] || 0);  // credits, hours, and the summary's activity counts: one decimal place
		const sections = Rules.CATS.map(category => {
			const rows = items.filter(e => e.cat === category.id), verifiable = category.verifiable;
			const heads = ['Activity', 'Organizer', 'Date', 'Hours', 'Credits'].concat(verifiable ? ['Ethics'] : [], ['']);
			const cols = () => el('colgroup', {}, ...['activity', 'organizer', 'date', 'hours', 'credits'].concat(verifiable ? ['ethics'] : [], ['tools']).map(k => el('col', { className: 'col-' + k })));
			// The title and column headings hold at the top while this table scrolls by (pin.js). They're a
			// table of their own with the same columns, scrolling sideways in step with the rows.
			const headWrap = el('div', { className: 'table-wrap table-head-wrap' }, el('table', { className: 'activity-table' + (verifiable ? ' verifiable' : '') }, cols(),
				el('thead', {}, el('tr', {}, ...heads.map((h, i) => el('th', { scope: 'col', className: i === 3 || i === 4 ? 'num' : '', textContent: h }))))));
			const bodyWrap = el('div', { className: 'table-wrap table-body-wrap' }, el('table', { className: 'activity-table' + (verifiable ? ' verifiable' : '') }, cols(),
				el('tbody', {}, ...(rows.length ? rows.map(e => tableRow(category, e)) : [el('tr', {}, el('td', { className: 'muted', colSpan: heads.length, textContent: 'None.' }))]),
					el('tr', { className: 'total' }, el('th', { scope: 'row', colSpan: 3, textContent: 'Total' }), el('td', { className: 'num', textContent: n(category.id + ':hours') }), el('td', { className: 'num', textContent: n(category.id + ':credits') }), el('td', { colSpan: verifiable ? 2 : 1 })))));
			const follow = (from, to) => from.addEventListener('scroll', () => { if (to.scrollLeft !== from.scrollLeft) to.scrollLeft = from.scrollLeft; }, { passive: true });
			follow(bodyWrap, headWrap);
			follow(headWrap, bodyWrap);
			return el('section', { className: 'table-section' },
				el('div', { className: 'table-section-head pin pin-3' }, el('h3', {}, category.name, el('span', { className: 'muted', textContent: verifiable ? ' verifiable' : ' non-verifiable' })), headWrap),
				bodyWrap);
		});
		const sumRow = (label, k, total) => el('tr', { className: total ? 'total' : '' }, el('th', { scope: 'row', textContent: label }), el('td', { textContent: n(k + ':count') }), el('td', { textContent: n(k + (k === 'eth' ? ':hours' : ':credits')) }));
		sections.push(el('section', { className: 'table-section' }, el('h3', { textContent: `Credit summary, ${year}` }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'data-table summary' },
				el('thead', {}, el('tr', {}, ...['Category', 'Activities', 'Credits'].map(h => el('th', { scope: 'col', textContent: h })))),
				el('tbody', {}, ...Rules.CATS.map(c => sumRow(c.name + (c.verifiable ? ' *' : ''), c.id)), sumRow('Verifiable', 'ver'), sumRow('Verifiable ethics (hours)', 'eth'), sumRow('Total', 'all', true)))),
			el('p', { className: 'small muted' }, '* verifiable. What to claim and bank is under ', el('button', { type: 'button', className: 'link', textContent: 'Reporting', onclick: () => showTab('years') }), '.')));
		$('table-body').replaceChildren(...sections);
	}
	function tableRow(category, entry) {
		const editButton = el('button', { type: 'button', className: 'icon-btn', innerHTML: ICON_EDIT }), deleteButton = el('button', { type: 'button', className: 'icon-btn', innerHTML: ICON_BIN });
		editButton.setAttribute('aria-label', `Edit ${entry.title}`);
		deleteButton.setAttribute('aria-label', `Delete ${entry.title}`);
		editButton.addEventListener('click', () => edit(entry.id));
		deleteButton.addEventListener('click', () => askDelete(entry, () => removeEntry(entry)));
		const k = Rules.kind(entry.kind);
		const tr = el('tr', {},
			el('td', { className: noEvidence(entry) ? 'has-missing' : '' }, noEvidence(entry) ? missingMark() : null, entry.title, k ? el('div', { className: 'small muted', textContent: k.name }) : null),
			el('td', { textContent: entry.org || '' }),
			el('td', { className: 'date' }, ...(entry.end && entry.end !== entry.date ? [entry.date, ' ', el('span', { className: 'date-to', textContent: 'to' }), el('br'), entry.end] : [entry.date])),
			el('td', { className: 'num', textContent: entry.hours === '' || entry.hours === undefined ? '' : formatHours(entry.hours) }),
			el('td', { className: 'num credits', textContent: oneDecimal(Rules.credits(entry)) }),
			category.verifiable ? el('td', { className: 'ethics', textContent: entry.ethics ? '\u2713' : '' }) : null,
			el('td', { className: 'tools' }, evidenceButton(entry), editButton, deleteButton));
		tr.dataset.id = entry.id;
		return tr;
	}

	// Opens the evidence in a new tab. It's a real link, so it can be right-clicked and copied too.
	function evidenceButton(e) {
		const url = evidenceLink(e);
		if (!url) return el('span', { className: 'icon-gap', 'aria-hidden': 'true' });  // keeps the pencils lined up
		const a = el('a', { className: 'icon-btn', href: url, target: '_blank', rel: 'noopener noreferrer', title: 'Open the evidence' });
		a.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M10 14a4.5 4.5 0 0 0 6.4 0l3.2-3.2a4.5 4.5 0 0 0-6.4-6.4l-1.1 1.1"/><path d="M14 10a4.5 4.5 0 0 0-6.4 0l-3.2 3.2a4.5 4.5 0 0 0 6.4 6.4l1.1-1.1"/></svg>';
		a.setAttribute('aria-label', `Open the evidence for ${e.title}`);
		return a;
	}

	// ── Years ────────────────────────────────────

	let draftClaim = null;  // the claim being changed, until saved
	function meters(yearLedger, compact) {
		const required = yearLedger.req, totals = yearLedger.totals, rows = [];
		const row = (label, have, need, ok, unit) => el('div', { className: 'meter-row' + (ok ? ' ok' : '') },
			el('span', { className: 'meter-label', textContent: label }),
			el('span', { className: 'meter' }, el('i', { style: `width: ${need ? Math.min(100, have / need * 100) : 100}%` })),
			el('span', { className: 'meter-value', textContent: `${formatShort(have)} of ${fmt(need)}${unit || ''}` }),
			el('span', { className: 'meter-check', textContent: ok ? '\u2713' : '' }));
		rows.push(row('Credits', totals.total, required.credits, yearLedger.met.credits));
		if (!yearLedger.old) rows.push(row('Verifiable', totals.verifiable, required.verifiable, yearLedger.met.verifiable));  // the program before 2024 had no verifiable minimum
		if (required.categories) rows.push(row('Categories', totals.categories, required.categories, yearLedger.met.categories));
		if (required.ethics) rows.push(row('Ethics', yearLedger.ethicsHours, 1, yearLedger.met.ethics));
		return el('div', { className: 'meters' + (compact ? ' compact' : '') }, ...rows);
	}
	function renderYears() {
		const ledgers = ledger(), yearLedger = ledgers[showYear], box = $('year-body');
		const change = adjustButton();
		if (!yearLedger || !yearLedger.req.member) { $('print-home').append($('print')); box.replaceChildren(el('p', { className: 'muted' }, yearLedger ? yearLedger.req.why + ' Nothing is needed this year.' : 'Nothing for this year.'), change); return; }
		const past = showYear < thisYear(), ahead = showYear > thisYear(), allMet = Object.values(yearLedger.met).every(Boolean);
		const status = allMet ? 'Requirements met' : ahead ? `Starts January 1, ${showYear}` : yearLedger.old && !yearLedger.recorded ? 'Nothing recorded yet' : past ? 'Requirements not met' : 'In progress';
		const part = (cls, ...kids) => el('div', { className: cls }, ...kids.filter(Boolean));
		box.replaceChildren(el('div', { className: 'year-grid' },
			el('div', { className: 'year-full year-head' }, el('h2', { textContent: String(showYear) }), el('span', { className: 'year-status' + (allMet ? ' ok' : yearLedger.old && !yearLedger.recorded ? '' : past ? ' bad' : ''), textContent: status })),
			part('year-main',
				el('p', { className: 'muted small' }, [yearLedger.req.why, (yearLedger.old ? `Needed ${oneDecimal(yearLedger.req.credits)} credits${yearLedger.req.categories ? ` from at least ${yearLedger.req.categories} categories` : ''}${yearLedger.req.ethics ? ', and an hour of verifiable ethics' : ''}.` : `Needs ${fmt(yearLedger.req.credits)} credits (${fmt(yearLedger.req.verifiable)} verifiable)${yearLedger.req.categories ? ` in ${yearLedger.req.categories} categories` : ''}${yearLedger.req.ethics ? ', and an hour of verifiable ethics' : ''}.`), showYear === thisYear() ? `Report it online by January 31, ${showYear + 1}.` : ''].filter(Boolean).join(' ')),
				meters(yearLedger),
				change,
				yearLedger.carried ? el('p', { className: 'small muted', textContent: `Includes credits carried over from the APEGS tracker. They count only from the year it says they were still banked going into.` }) : null,
				yearLedger.req.ethics && !yearLedger.met.ethics && !yearLedger.old ? el('p', { className: 'warn', textContent: `No verifiable ethics hour yet${yearLedger.ethicsHours ? ` (${formatHours(yearLedger.ethicsHours)} h so far)` : ''}. Tick "Ethics" on a verifiable activity, like an APEGS ethics module.` }) : null),
			part('year-side', earnedBlock(yearLedger)),
			...(yearLedger.old ? [part('year-main', reportedBlock(yearLedger)), part('year-side', el('section', { className: 'card' }, el('h3', { textContent: 'The program before 2024' }), el('p', { className: 'small muted', textContent: '80 credits a year from at least 3 of six categories, each up to its maximum, and an hour of verifiable ethics (recorded under Formal Activity). Professional Practice counted 1 credit for every 15 hours of work.' }), el('p', { className: 'small muted', textContent: 'Record here what you reported to APEGS for the year. Those years stand on their own: nothing from them banks into 2024 onwards.' })))]
				: [part('year-main', claimBlock(yearLedger, ledgers)), part('year-side', bankBlock(yearLedger))]),
			...planBlock()));
	}

	function earnedBlock(L) {
		const rows = Rules.CATS.map(c => el('tr', {}, el('th', { scope: 'row', textContent: c.short + (c.verifiable ? ' *' : '') }), el('td', { textContent: oneDecimal(L.earned[c.id] || 0) })));
		return el('section', { className: 'card' }, el('h3', { textContent: L.old ? `Logged here for ${L.year}` : `Earned in ${L.year}` }),
			el('table', { className: 'data-table' }, el('tbody', {}, ...rows, el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), el('td', { textContent: oneDecimal(L.earnedTotal) })))),
			el('p', { className: 'small muted', textContent: '* verifiable' }));
	}

	// What to report online: credits by category, from this year and the two before
	function claimBlock(yearLedger, all) {
		const year = yearLedger.year, years = [year - 2, year - 1, year].filter(fy => Rules.isOld(fy) === Rules.isOld(year)), claim = draftClaim || yearLedger.claim, editingClaim = !!draftClaim;  // nothing banks across into 2024
		const avail = yearLedger.avail, head = el('tr', {}, el('th', { textContent: 'Category' }), ...years.map(fy => el('th', { textContent: fy === year ? `From ${fy}` : `Banked ${fy}` })), el('th', { textContent: 'Claim' }));
		const body = Rules.CATS.map(category => {
			const cells = years.map(fromYear => {
				const have = (avail[fromYear] && avail[fromYear][category.id]) || 0, v = (claim[fromYear] && claim[fromYear][category.id]) || 0;
				if (!editingClaim) return el('td', { className: v ? '' : 'muted', textContent: v ? oneDecimal(v) : '\u2013' });
				const input = el('input', { type: 'text', inputMode: 'decimal', value: v ? fmt(v) : '', placeholder: have ? `of ${oneDecimal(have)}` : '0', className: 'claim-input' });  // any amount: what you reported in APEGS Central, even if it isn't all logged here
				input.setAttribute('aria-label', `${category.short} from ${fromYear}`);
				input.addEventListener('input', () => {
					const n = Rules.toNumber(input.value);
					draftClaim[fromYear] = draftClaim[fromYear] || {};
					if (n > 0) draftClaim[fromYear][category.id] = n; else delete draftClaim[fromYear][category.id];
					updateClaimTotals();
				});
				return el('td', {}, input);
			});
			return el('tr', {}, el('th', { scope: 'row', textContent: category.short + (category.verifiable ? ' *' : '') }), ...cells, (() => { const td = el('td', { className: 'claim-total' }); td.dataset.cat = category.id; return td; })());
		});
		const totalsRow = el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), ...years.map(() => el('td')), el('td', { id: 'claim-sum' }));
		// The ethics hour: reported in APEGS Central as done, whether or not the activity is logged here
		const ticked = !!(claim[year] && claim[year].ethics), logged = yearLedger.ethicsHours >= 1 && !ticked;
		// Its own line under the table, not in the banked columns: the ethics hour is needed every year and can't be banked
		let ethLine;
		if (editingClaim) {
			const box = el('input', { type: 'checkbox', className: 'box-check', id: 'claim-ethics', checked: ticked });
			box.addEventListener('change', () => { draftClaim[year] = draftClaim[year] || {}; if (box.checked) draftClaim[year].ethics = 1; else delete draftClaim[year].ethics; });
			ethLine = el('div', { className: 'ethics-line' }, el('span', { className: 'ethics-name', textContent: `Ethics hour for ${year}` }), el('label', { className: 'check' }, box, 'Reported as done'));
		} else ethLine = el('div', { className: 'ethics-line' }, el('span', { className: 'ethics-name', textContent: `Ethics hour for ${year}` }), el('span', { className: ticked || logged ? 'ethics-done' : 'muted', textContent: ticked ? '\u2713 Reported as done' : logged ? '\u2713 Done (logged here)' : 'Not done yet' }));
		ethLine.append(el('span', { className: 'small muted ethics-note', textContent: 'Needed every year; it can\u2019t be banked.' }));
		const totals = Rules.claimTotals(claim);
		const note = editingClaim ? 'Fill in what you reported in APEGS Central, for each category and the year the credits are from. Any amount works, even if the activities aren\u2019t logged here.' : yearLedger.recorded ? 'This is what you recorded as reported online.' : 'Suggested: what to report online, using your oldest banked credits first so the fewest expire. Mark it as reported once you\u2019ve entered it in APEGS Central, or change it first.';
		const buttons = editingClaim
			? [el('button', { type: 'button', className: 'main', textContent: 'Save claim', onclick: () => { const c = {}; for (const [fy, cats] of Object.entries(draftClaim)) { const k = Object.fromEntries(Object.entries(cats).filter(([, v]) => v > 0)); if (Object.keys(k).length) c[fy] = k; } data.claims[year] = c; stamp('claims', year); draftClaim = null; queue({ type: 'claims' }); renderYears(); sync(); } }),
				el('button', { type: 'button', textContent: 'Cancel', onclick: () => { draftClaim = null; renderYears(); } }),
				el('button', { type: 'button', textContent: 'Use suggestion', onclick: () => { draftClaim = JSON.parse(JSON.stringify(Rules.suggest(yearLedger.req, yearLedger.avail, year))); renderYears(); } })]
			: [el('button', { type: 'button', className: yearLedger.recorded ? '' : 'main', textContent: yearLedger.recorded ? 'Change' : 'Mark as reported', onclick: () => { if (yearLedger.recorded) { draftClaim = JSON.parse(JSON.stringify(claim)); renderYears(); } else { data.claims[year] = JSON.parse(JSON.stringify(claim)); stamp('claims', year); queue({ type: 'claims' }); renderYears(); sync(); } } }),
				!yearLedger.recorded ? el('button', { type: 'button', textContent: 'Enter manually', onclick: () => { draftClaim = JSON.parse(JSON.stringify(claim)); renderYears(); } }) : null,
				yearLedger.recorded ? el('button', { type: 'button', className: 'quiet', textContent: 'Go back to the suggestion', onclick: () => { if (!confirm(`Forget what you recorded for ${year}, and go back to the suggestion?`)) return; delete data.claims[year]; stamp('claims', year); queue({ type: 'claims' }); renderYears(); sync(); } }) : null];
		const block = el('section', { className: 'card' }, el('h3', { textContent: 'What to report online' }),
			el('p', { className: 'small muted', textContent: note }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'data-table claim' }, el('thead', {}, head), el('tbody', {}, ...body, totalsRow))),
			ethLine,
			el('p', { className: 'small muted', textContent: `* verifiable. Claimed: ${credits(totals.total)}, ${oneDecimal(totals.verifiable)} verifiable, in ${totals.categories} ${totals.categories === 1 ? 'category' : 'categories'}.`, id: 'claim-line' }),
			yearLedger.over.length ? el('p', { className: 'small muted', textContent: `More than is logged here: ${yearLedger.over.map(o => `${oneDecimal(o.by)} ${Rules.category(o.cat).short.toLowerCase()} from ${o.year}`).join(', ')}. That\u2019s fine if it\u2019s what you reported; nothing is left banked from there.` }) : null,
			el('div', { className: 'row' }, ...buttons.filter(Boolean)));
		requestAnimationFrame(updateClaimTotals);
		return block;
		function updateClaimTotals() {
			const c = draftClaim || claim;
			for (const td of document.querySelectorAll('.claim-total')) {
				const n = Rules.round(years.reduce((s, fy) => s + ((c[fy] && c[fy][td.dataset.cat]) || 0), 0));
				td.textContent = n ? oneDecimal(n) : '\u2013';
			}
			const tt = Rules.claimTotals(c), sum = $('claim-sum'), line = $('claim-line');
			if (sum) sum.textContent = oneDecimal(tt.total);
			if (line) line.textContent = `* verifiable. Claimed: ${credits(tt.total)}, ${oneDecimal(tt.verifiable)} verifiable, in ${tt.categories} ${tt.categories === 1 ? 'category' : 'categories'}.`;
		}
	}

	// Before 2024: what you reported, laid out like APEGS Central's form at the time
	function reportedBlock(yearLedger) {
		const year = yearLedger.year, reported = Object.assign({}, yearLedger.reported);
		const box = (c) => {
			const one = n => Number(n).toFixed(1);  // one decimal place, like APEGS Central
			const i = el('input', { type: 'text', inputMode: 'decimal', className: 'claim-input', value: reported[c.id] ? one(reported[c.id]) : '', placeholder: '0.0' });
			i.setAttribute('aria-label', `${c.name}, credits reported`);
			i.addEventListener('input', () => { const n = Rules.toNumber(i.value); if (n > 0) reported[c.id] = Rules.round(n); else delete reported[c.id]; update(); });
			i.addEventListener('blur', () => { const n = Rules.toNumber(i.value); i.value = n > 0 ? one(n) : ''; });
			return i;
		};
		const ethicsBox = el('input', { type: 'checkbox', className: 'box-check', checked: !!reported.ethics, id: 'reported-ethics' });
		ethicsBox.addEventListener('change', () => { if (ethicsBox.checked) reported.ethics = 1; else delete reported.ethics; update(); });
		const logged = c => { const n = c.id === 'practice' ? 0 : (yearLedger.earned[c.id] || 0); return n ? `${oneDecimal(n)} logged` : ''; };
		const totalBox = el('span', { className: 'total-box' }), totalCell = el('td', {}, totalBox), line = el('p', { className: 'small muted' });
		const save = el('button', { type: 'button', className: 'main', textContent: yearLedger.recorded ? 'Save changes' : 'Save as reported', disabled: true, onclick: () => {
			const clean = Object.fromEntries(Object.entries(reported).filter(([, v]) => v > 0));
			if (Object.keys(clean).length) data.claims[year] = { [year]: clean }; else delete data.claims[year];
			stamp('claims', year); queue({ type: 'claims' }); renderYears(); sync();
			say(`Saved what you reported for ${year}.`);
		} });
		const start = JSON.stringify(yearLedger.reported);
		function update() {
			const t = Rules.oldTotals(reported);
			totalBox.textContent = t.total.toFixed(1);
			const over = Rules.OLD_CATS.filter(c => (reported[c.id] || 0) > c.max).map(c => c.name);
			line.textContent = `${oneDecimal(t.total)} of ${oneDecimal(yearLedger.req.credits)} credits, in ${t.categories} of ${yearLedger.req.categories} categories, ethics ${t.ethics ? 'done' : 'not ticked'}.` + (over.length ? ` Over the maximum, so only the maximum counts: ${over.join(', ')}.` : '');
			save.disabled = JSON.stringify(Object.fromEntries(Object.entries(reported).filter(([, v]) => v > 0))) === start;
		}
		const block = el('section', { className: 'card' }, el('h3', { textContent: `What you reported for ${year}` }),
			el('p', { className: 'small muted', textContent: 'The credits you entered in APEGS Central for the year, so they\u2019re kept with your log. Activities logged here are shown for comparison.' }),
			el('div', { className: 'table-wrap' }, el('table', { className: 'data-table claim reported' },
				el('thead', {}, el('tr', {}, ...['Category', 'Credits', '', ''].map(h => el('th', { textContent: h })))),
				el('tbody', {},
					el('tr', {}, el('th', { scope: 'row' }, el('label', { htmlFor: 'reported-ethics', textContent: 'Ethics training' })), el('td', {}, el('span', { className: 'check-cell' }, ethicsBox)), el('td', {}, el('label', { htmlFor: 'reported-ethics', className: 'muted small', textContent: 'Yes' })), el('td')),
					...Rules.OLD_CATS.map(c => el('tr', {}, el('th', { scope: 'row', textContent: c.name }), el('td', {}, box(c)), el('td', { className: 'muted small', textContent: `max ${c.max}` }), el('td', { className: 'muted small', textContent: logged(c) }))),
					el('tr', { className: 'total' }, el('th', { scope: 'row', textContent: 'Total' }), totalCell, el('td'), el('td'))))),
			line,
			el('div', { className: 'row' }, save));
		update();
		return block;
	}

	function bankBlock(yearLedger) {
		const year = yearLedger.year, rows = [];
		for (const fy of [year - 1, year]) {
			const b = yearLedger.bank[fy];
			if (!b) continue;
			for (const c of Rules.CATS) if (b[c.id]) rows.push(el('tr', {}, el('td', { textContent: c.short + (c.verifiable ? ' *' : '') }), el('td', { textContent: oneDecimal(b[c.id]) }), el('td', { textContent: String(fy) }), el('td', { textContent: `End of ${fy + 2}` })));
		}
		const exp = Object.entries(yearLedger.expiring);
		return el('section', { className: 'card' }, el('h3', { textContent: `Banked after ${year}` }),
			rows.length ? el('div', { className: 'table-wrap' }, el('table', { className: 'data-table' }, el('thead', {}, el('tr', {}, ...['Category', 'Credits', 'Earned', 'Expires'].map(t => el('th', { textContent: t })))), el('tbody', {}, ...rows))) : el('p', { className: 'muted', textContent: 'Nothing banked.' }),
			exp.length ? el('p', { className: 'small muted', textContent: `Expired at the end of ${year}, unused from ${year - 2}: ${exp.map(([c, v]) => `${oneDecimal(v)} ${Rules.category(c).short.toLowerCase()}`).join(', ')}.` }) : null,
			el('p', { className: 'small muted', textContent: 'Banked credits last two years after the year they were earned. The ethics hour can\u2019t be banked.' }));
	}

	// The CPD Plan for the year: needed by APEGS, kept here and printed with the year
	let editingPlan = false;
	function planBlock() {
		const year = showYear, plan = data.plans[year] || {}, hasPlan = !!(plan.job || plan.area || plan.planned || plan.goals);
		if (!hasPlan) editingPlan = true;
		const field = (id, label, value, hint) => el('div', {}, el('label', { htmlFor: id }, label, hint ? el('span', { className: 'muted', style: 'font-weight: 400', textContent: ` ${hint}` }) : null), el('textarea', { id, rows: id === 'plan-job' ? 1 : 3, value: value || '' }));
		const prev = data.plans[year - 1];
		const form = el('section', { className: 'card plan' }, el('h3', { textContent: `CPD Plan for ${year}` }),
			el('p', { className: 'small muted', textContent: 'APEGS asks for a written plan each year: your job title, scope of practice, and the learning you plan to do.' }),
			field('plan-job', 'Job title', plan.job, '(if it changed during the year, one per line, with when)'),
			field('plan-area', 'Scope of practice', plan.area),
			field('plan-goals', 'Goals', plan.goals, '(optional)'),
			field('plan-list', 'Planned activities', plan.planned, '(one per line)'));
		form.querySelectorAll('textarea').forEach(i => { i.readOnly = !editingPlan; i.classList.toggle('locked', !editingPlan); i.addEventListener('input', () => growToFit(i)); });
		requestAnimationFrame(() => form.querySelectorAll('textarea').forEach(growToFit));
		const save = el('button', { type: 'button', className: 'main', textContent: 'Save plan', disabled: !editingPlan, onclick: () => {
			data.plans[year] = { job: $('plan-job').value.trim(), area: $('plan-area').value.trim(), goals: $('plan-goals').value.trim(), planned: $('plan-list').value.trim(), updated: new Date().toISOString() };
			editingPlan = false; queue({ type: 'plans' }); renderYears(); sync();
		} });
		const side = el('div', { className: 'plan-side' },
			el('div', { className: 'row' }, save,
				el('button', { type: 'button', textContent: editingPlan && hasPlan ? 'Cancel' : 'Edit', disabled: !hasPlan, onclick: () => { editingPlan = !editingPlan; renderYears(); } }),
				!hasPlan && prev ? el('button', { type: 'button', textContent: `Start from ${year - 1}\u2019s`, onclick: () => { data.plans[year] = Object.assign({}, prev, { updated: new Date().toISOString() }); editingPlan = true; renderYears(); } }) : null),
			el('div', { className: 'print-side' }, el('h3', { textContent: `Report for ${year}` }), el('p', { className: 'small muted', textContent: 'A report of the year for APEGS: your details, requirements, activities, credits, claims, bank and plan, with a line to sign. For an audit, the evidence list shows each verifiable activity and the document that proves it. Or download the year\u2019s activities as a spreadsheet.' }), el('div', { className: 'row' }, $('print'), el('button', { type: 'button', id: 'year-evidence', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M9 11l2 2 4-4"/><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/></svg><span>Print evidence list</span>', onclick: () => { buildEvidence(year); setTimeout(() => print(), 50); } }), el('button', { type: 'button', id: 'year-csv', innerHTML: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg><span>Download CSV</span>', onclick: () => downloadCsv(Object.values(data.entries).filter(e => Rules.yearOf(e) === year), `cpd-activities-${year}.csv`) }))));
		return [el('div', { className: 'year-main' }, form), el('div', { className: 'year-side' }, side)];
	}

	// ── Printing a year ──────────────────────────

	$('print').addEventListener('click', () => { buildPrint(showYear); setTimeout(() => print(), 50); });
	function buildPrint(year) {
		const yearLedger = ledger()[year], settings = data.settings, plan = data.plans[year] || {};
		const items = Object.values(data.entries).filter(e => Rules.yearOf(e) === year).sort((a, b) => a.date.localeCompare(b.date));
		const tableRow = (cells, th) => el('tr', {}, ...cells.map(c => el(th ? 'th' : 'td', { textContent: c })));
		const totals = yearLedger ? yearLedger.totals : { total: 0, verifiable: 0, categories: 0 };
		const parts = [
			el('h1', { textContent: `Continuing Professional Development, ${year}` }),
			el('p', { className: 'print-subtitle', textContent: 'Annual activity record for APEGS' }),
			el('table', { className: 'print-details' }, el('tbody', {},
				tableRow(['Name', settings.name || '']), tableRow(['Member number', settings.number || '']), designationFor(year) ? tableRow(['Designation', designationFor(year)]) : null, tableRow(['Reporting year', String(year)]),
				plan.job ? tableRow(['Job title', plan.job]) : null, plan.area ? tableRow(['Scope of practice', plan.area]) : null)),
		];
		if (yearLedger && yearLedger.req.member) {
			parts.push(el('h2', { textContent: 'Requirements' }), el('table', {}, el('thead', {}, tableRow(['', 'Needed', 'Claimed'], true)), el('tbody', {},
				tableRow(['Credits', oneDecimal(yearLedger.req.credits), oneDecimal(totals.total)]),
				yearLedger.old ? null : tableRow(['Verifiable credits', oneDecimal(yearLedger.req.verifiable), oneDecimal(totals.verifiable)]),
				yearLedger.req.categories ? tableRow(['Categories', String(yearLedger.req.categories), String(totals.categories)]) : null,
				yearLedger.req.ethics ? tableRow(['Verifiable ethics (hours)', '1', formatHours(yearLedger.ethicsHours)]) : null)),
			yearLedger.req.why ? el('p', { className: 'print-note', textContent: yearLedger.req.why }) : null);
		}
		parts.push(el('h2', { textContent: 'Activities' }),
			items.length ? el('table', { className: 'print-activities' }, el('colgroup', {}, ...['date', 'activity', 'organizer', 'category', 'hours', 'credits'].map(k => el('col', { className: 'print-' + k }))), el('thead', {}, tableRow(['Date', 'Activity', 'Organizer', 'Category', 'Hours', 'Credits'], true)), el('tbody', {},
				...items.map(e => { const c = Rules.category(e.cat), k = Rules.kind(e.kind); return el('tr', {}, el('td', {}, e.date, e.end && e.end !== e.date ? el('div', { className: 'print-note', textContent: `to ${e.end}` }) : null), el('td', {}, e.title, e.ethics ? el('span', { className: 'print-ethics', textContent: ' (ethics)' }) : null, k ? el('div', { className: 'print-note', textContent: k.name }) : null, e.notes ? el('div', { className: 'print-note', textContent: e.notes }) : null), el('td', {}, e.org || '', e.location ? el('div', { className: 'print-note', textContent: e.location }) : null), el('td', {}, c.name, c.verifiable ? el('div', { className: 'print-note', textContent: 'Verifiable' }) : null), el('td', { className: 'print-number', textContent: e.hours === '' || e.hours === undefined ? '' : formatHours(e.hours) }), el('td', { className: 'print-number', textContent: oneDecimal(Rules.credits(e)) })); }))) : el('p', { textContent: 'No activities logged.' }));
		if (yearLedger && yearLedger.old) {
			// Before 2024: what was reported, each category up to its maximum
			const rep = yearLedger.reported || {};
			parts.push(el('h2', { textContent: 'Reported to APEGS' }), el('table', {}, el('thead', {}, tableRow(['Category', 'Maximum', 'Reported', 'Counted'], true)), el('tbody', {},
				tableRow(['Ethics training', '', rep.ethics ? 'Yes' : 'No', '']),
				...Rules.OLD_CATS.map(c => { const v = Rules.toNumber(rep[c.id]) || 0; return tableRow([c.name, oneDecimal(c.max), v ? oneDecimal(v) : '', v ? oneDecimal(Math.min(v, c.max)) : '']); }),
				tableRow(['Total', '', '', oneDecimal(totals.total)]))),
				el('p', { className: 'print-note', textContent: yearLedger.recorded ? 'Under the CPD program before 2024: 80 credits from at least 3 categories, and an hour of verifiable ethics.' : 'Nothing recorded as reported for this year.' }));
		}
		if (yearLedger && !yearLedger.old) {
			parts.push(el('h2', { textContent: 'Credits by category' }), el('table', {}, el('thead', {}, tableRow(['Category', `Earned in ${year}`, `Claimed from ${year - 2}`, `Claimed from ${year - 1}`, `Claimed from ${year}`, 'Total claimed'], true)), el('tbody', {},
				...Rules.CATS.map(c => { const g = fy => (yearLedger.claim[fy] && yearLedger.claim[fy][c.id]) || 0; return tableRow([c.name + (c.verifiable ? ' (verifiable)' : ''), oneDecimal(yearLedger.earned[c.id] || 0), oneDecimal(g(year - 2)), oneDecimal(g(year - 1)), oneDecimal(g(year)), oneDecimal(g(year - 2) + g(year - 1) + g(year))]); }),
				tableRow(['Total', oneDecimal(yearLedger.earnedTotal), '', '', '', oneDecimal(totals.total)]))),
			el('p', { className: 'print-note', textContent: yearLedger.recorded ? 'Claimed: as reported online.' : 'Claimed: suggested, not yet recorded as reported.' }));
			const bankRows = [];
			for (const fy of [year - 1, year]) if (yearLedger.bank[fy]) for (const c of Rules.CATS) if (yearLedger.bank[fy][c.id]) bankRows.push(tableRow([c.name, oneDecimal(yearLedger.bank[fy][c.id]), String(fy), `End of ${fy + 2}`]));
			parts.push(el('h2', { textContent: `Banked after ${year}` }), bankRows.length ? el('table', {}, el('thead', {}, tableRow(['Category', 'Credits', 'Earned', 'Expires'], true)), el('tbody', {}, ...bankRows)) : el('p', { textContent: 'Nothing banked.' }));
			const exp = Object.entries(yearLedger.expiring);
			if (exp.length) parts.push(el('p', { className: 'print-note', textContent: `Expired unused at the end of ${year}, from ${year - 2}: ${exp.map(([c, v]) => `${oneDecimal(v)} ${Rules.category(c).name}`).join(', ')}.` }));
		}
		if (plan.planned || plan.goals) parts.push(el('h2', { textContent: `CPD Plan for ${year}` }), plan.goals ? el('p', { className: 'print-keep-lines', textContent: plan.goals }) : null, plan.planned ? el('ul', {}, ...plan.planned.split('\n').map(l => l.trim()).filter(Boolean).map(l => el('li', { textContent: l.replace(/^[-•*]\s*/, '') }))) : null);
		parts.push(el('p', { className: 'print-certify', textContent: 'I certify that the information above is true and correct.' }),
			el('div', { className: 'print-sign' }, el('span', { textContent: 'Signature' }), el('span', { textContent: 'Date' })),
			el('p', { className: 'print-foot' }, `Printed on ${today()}`, el('br'), yearLedger && yearLedger.old ? 'Requirements follow the APEGS Continuing Professional Development Program, March 2021.' : 'Requirements follow the APEGS Continuing Professional Development Program, January 2026.'));
		$('print-sheet').replaceChildren(...parts.filter(Boolean));
	}
	addEventListener('beforeprint', () => { if (!$('print-sheet').childElementCount) buildPrint(showYear); });
	addEventListener('afterprint', () => $('print-sheet').replaceChildren());

	// For an audit: each verifiable activity and the document that shows it, with a box to tick once it's attached
	function buildEvidence(y) {
		const s = data.settings, items = Object.values(data.entries).filter(e => Rules.yearOf(e) === y && Rules.category(e.cat).verifiable && !Rules.carriedFor(e)).sort((a, b) => a.date.localeCompare(b.date));
		const missing = items.filter(noEvidence).length;
		const parts = [
			el('h1', { textContent: `Evidence of completion, ${y}` }),
			el('p', { className: 'print-subtitle', textContent: `Verifiable activities, and the document that shows each one${s.name ? `. ${s.name}` : ''}${s.number ? `, member ${s.number}` : ''}.` }),
			items.length ? el('table', { className: 'print-activities print-evidence' },
				el('colgroup', {}, ...['tick', 'date', 'activity', 'category', 'credits', 'proof'].map(k => el('col', { className: 'evidence-' + k }))),
				el('thead', {}, el('tr', {}, ...['', 'Date', 'Activity', 'Category', 'Credits', 'Evidence'].map(h => el('th', { textContent: h })))),
				el('tbody', {}, ...items.map(e => el('tr', {},
					el('td', { className: 'print-tick-cell' }, el('span', { className: 'print-tick-box' })),
					el('td', {}, e.date, e.end && e.end !== e.date ? el('div', { className: 'print-note', textContent: `to ${e.end}` }) : null),
					el('td', {}, e.title, e.org ? el('div', { className: 'print-note', textContent: e.org }) : null),
					el('td', { textContent: Rules.category(e.cat).short + (e.ethics ? ', ethics' : '') }),
					el('td', { className: 'print-number', textContent: oneDecimal(Rules.credits(e)) }),
					el('td', { className: noEvidence(e) ? 'print-missing' : '' }, noEvidence(e) ? 'Not noted yet' : (e.verif || ''), e.link ? el('div', { className: 'print-note' }, el('a', { href: e.link, textContent: shortLink(e.link) })) : null))))) : el('p', { textContent: 'No verifiable activities logged this year.' }),
			missing ? el('p', { className: 'print-note', textContent: `${missing} ${missing === 1 ? 'activity has' : 'activities have'} no evidence noted. Add what it is and where it's kept in the tracker.` }) : null,
			el('p', { className: 'print-foot' }, `Printed on ${today()}`, el('br'), 'APEGS may ask for proof of verifiable activities in a CPD audit: certificates, transcripts, attendance records or agendas.'),
		];
		$('print-sheet').replaceChildren(...parts.filter(Boolean));
	}

	// ── A bubble above Settings until a Sheet is connected ──

	// Closing it hides it until the page is opened again
	let nudgeClosed = false;
	function showNudge() {
		$('nudge').hidden = connected() || syncer.kind() === 'file' || nudgeClosed;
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
		const viewport = window.visualViewport;
		if (viewport) {
			// With the keyboard up, Safari shifts the page; an open pop-up is placed in what's actually
			// on screen, above the keyboard, so the box you're typing in stays visible
			const fitDialogs = () => {
				document.documentElement.style.setProperty('--vh', viewport.height + 'px');
				const keyboard = viewport.height < innerHeight - 80;
				document.querySelectorAll('dialog[open]').forEach(d => {
					if (keyboard) Object.assign(d.style, { top: viewport.offsetTop + 8 + 'px', bottom: 'auto', margin: '0 auto', maxHeight: viewport.height - 16 + 'px' });
					else Object.assign(d.style, { top: '', bottom: '', margin: '', maxHeight: '' });
					const f = d.querySelector(':focus');
					if (keyboard && f && f.matches('input, textarea, select')) { d.scrollTop = 0; f.scrollIntoView({ block: 'nearest' }); }
				});
			};
			viewport.addEventListener('resize', fitDialogs);
			viewport.addEventListener('scroll', fitDialogs);
			fitDialogs();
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
	const DETAIL_IDS = ['member-name', 'member-number', 'member-joined'];
	// Designations over time, kept as lines of "date designation" (a line with no date: from the start)
	const designations = text => String(text || '').split('\n').map(l => l.trim()).filter(Boolean).map(l => { const m = l.match(/^(\d{4}-\d{2}-\d{2})\s+(.+)$/); return m ? { from: m[1], name: m[2].trim() } : { from: '', name: l }; }).sort((a, b) => a.from.localeCompare(b.from));
	// The designation you held in a year: the one in force on January 1, then any that started during it
	function designationFor(y) {
		const list = designations(data.settings.designation), start = `${y}-01-01`, end = `${y}-12-31`;
		const before = list.filter(d => d.from <= start).pop(), during = list.filter(d => d.from > start && d.from <= end);
		if (!before && during.length <= 1) return during.length ? during[0].name : '';  // the year you got your first
		return (before ? [before.name] : []).concat(during.map(d => `${d.name} from ${d.from}`)).join(', then ');
	}

	function designationRow(d) {
		const name = el('input', { type: 'text', autocomplete: 'off', placeholder: 'P.Geo., P.Eng., GIT\u2026', value: d ? d.name : '' });
		const from = el('input', { type: 'date', value: d ? d.from : '' });
		const bin = el('button', { type: 'button', className: 'icon-btn', innerHTML: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/></svg>', onclick: () => { row.remove(); } });
		name.setAttribute('aria-label', 'Designation'); from.setAttribute('aria-label', 'From'); bin.setAttribute('aria-label', 'Remove this designation');
		const row = el('div', { className: 'designation-row' }, name, el('label', { className: 'designation-from' }, el('span', { textContent: 'from' }), from), bin);
		return row;
	}
	function fillDetails() {
		const s = data.settings;
		$('member-name').value = s.name || ''; $('member-number').value = s.number || ''; $('member-joined').value = s.joined || '';
		const list = designations(s.designation);
		$('designation-rows').replaceChildren(...(list.length ? list : [null]).map(designationRow));
		editingDetails = !(s.name || s.number || s.joined);
		showDetails();
	}
	function showDetails() {
		const locked = !editingDetails;
		for (const id of DETAIL_IDS) { $(id).readOnly = locked; $(id).classList.toggle('locked', locked); }
		$('designation-rows').querySelectorAll('input').forEach(i => { i.readOnly = locked; i.classList.toggle('locked', locked); });
		$('designation-rows').classList.toggle('locked', locked);
		$('add-designation').hidden = locked;
		$('save-details').disabled = locked;
		$('edit-details').disabled = !(data.settings.name || data.settings.number || data.settings.joined);
		$('edit-details').textContent = editingDetails ? 'Cancel' : 'Edit';
	}
	$('add-designation').addEventListener('click', () => { const r = designationRow(null); $('designation-rows').append(r); r.querySelector('input').focus(); });
	$('edit-details').addEventListener('click', () => { if (editingDetails) { fillDetails(); editingDetails = false; showDetails(); } else { editingDetails = true; showDetails(); $('member-name').focus(); } $('details-status').textContent = ''; });
	$('save-details').addEventListener('click', () => {
		const joined = $('member-joined').value;
		if (joined && joined > today()) { $('details-status').textContent = 'The date you joined is in the future.'; return; }
		const des = [...$('designation-rows').querySelectorAll('.designation-row')].map(r => { const [n, f] = r.querySelectorAll('input'); return { name: n.value.trim(), from: f.value }; }).filter(d => d.name);
		if (des.filter(d => !d.from).length > 1) { $('details-status').textContent = 'Give each designation after the first the date it started.'; return; }
		data.settings = { name: $('member-name').value.trim(), number: $('member-number').value.trim(), designation: des.sort((a, b) => a.from.localeCompare(b.from)).map(d => (d.from ? d.from + ' ' : '') + d.name).join('\n'), joined };
		editingDetails = false;
		stamp('settings');
		queue({ type: 'settings' });
		showDetails();
		const first = joined ? Rules.requirement(Number(joined.slice(0, 4)), data.settings, data.reqs) : null;
		$('details-status').textContent = 'Saved.' + (first ? ` ${first.why} In ${joined.slice(0, 4)} you needed ${oneDecimal(first.credits)} credits.` : '');
		renderAll();
		sync();
	});

	// ── Settings: a year with different requirements ──

	function requirementText(r) { return `${oneDecimal(r.credits)} credits, ${oneDecimal(r.verifiable)} verifiable, from ${fmt(r.categories)} ${Number(r.categories) === 1 ? 'category' : 'categories'}${r.ethics === false ? ', no ethics hour' : ', plus an hour of ethics'}`; }
	// A pop-up for one year: shows what the year needs without a change, starts from that, and says what it will be
	function openRequirement(y) {
		const first = Math.min(firstYear(), thisYear() - 5), last = Math.max(lastYear(), thisYear()) + 1;
		$('requirement-year').replaceChildren(...Array.from({ length: last - first + 1 }, (_, i) => last - i).map(n => el('option', { value: n, textContent: n + (data.reqs[n] ? ' (changed)' : ''), selected: n === y })));
		fillRequirement();
		$('requirement-dialog').showModal();
	}
	function fillRequirement() {
		const y = Number($('requirement-year').value), o = data.reqs[y], std = Rules.requirement(y, data.settings, {}), v = o || std;
		$('requirement-standard').textContent = !std.member ? `${std.why} Nothing is needed that year unless you set it here.` : `Without a change, ${y} needs ${requirementText(std)}.${std.why ? ' ' + std.why : ''}`;
		$('required-credits').value = fmt(v.credits); $('required-verifiable').value = fmt(v.verifiable); $('required-categories').value = fmt(v.categories);
		$('required-ethics').checked = v.ethics !== false;
		$('requirement-reason').value = o ? o.reason || '' : '';
		$('requirement-remove').hidden = !o;
		previewRequirement();
	}
	function draftRequirement() { return { credits: Rules.toNumber($('required-credits').value), verifiable: Rules.toNumber($('required-verifiable').value), categories: Rules.toNumber($('required-categories').value), ethics: $('required-ethics').checked, reason: $('requirement-reason').value.trim() }; }
	function previewRequirement() {
		const y = Number($('requirement-year').value), d = draftRequirement();
		const bad = d.credits === '' || d.verifiable === '' || d.categories === '' ? 'Fill in all three numbers. Use 0 for none.' : d.verifiable > d.credits ? 'Verifiable credits can\u2019t be more than the total.' : d.categories > 5 ? 'There are only 5 categories.' : '';
		$('requirement-preview').textContent = bad || `With this, ${y} will need ${requirementText(d)}.`;
		$('requirement-preview').classList.toggle('warn', !!bad);
		$('requirement-save').disabled = !!bad;
	}
	$('requirement-year').addEventListener('change', fillRequirement);
	for (const id of ['required-credits', 'required-verifiable', 'required-categories', 'required-ethics']) $(id).addEventListener('input', previewRequirement);
	$('requirement-save').addEventListener('click', () => {
		const y = Number($('requirement-year').value), d = draftRequirement();
		data.reqs[y] = d;
		stamp('reqs', y);
		queue({ type: 'reqs' });
		$('requirement-dialog').close();
		renderAll(); sync();
		say(`Saved: ${y} needs ${requirementText(d)}.`);
	});
	$('requirement-remove').addEventListener('click', () => {
		const y = Number($('requirement-year').value);
		delete data.reqs[y];
		stamp('reqs', y);
		queue({ type: 'reqs' });
		$('requirement-dialog').close();
		renderAll(); sync();
		say(`${y} is back to the standard requirements.`);
	});

	// ── The Sheet connection ─────────────────────
	// Once connected, the address and key are locked until you tap Edit.

	let editingSheet = false;
	function showConnection(message) {
		const connected = syncer.sheetOn(), locked = connected && !editingSheet;  // the Sheet itself, whichever place is chosen
		for (const id of ['sheet-url', 'sheet-key']) { $(id).readOnly = locked; $(id).classList.toggle('locked', locked); }
		$('connect').disabled = locked;
		$('edit-sheet').disabled = !connected;
		$('edit-sheet').textContent = editingSheet ? 'Cancel' : 'Edit';
		$('disconnect').hidden = !(connected && editingSheet);
		$('sheet-state').className = 'sheet-state' + (connected ? ' on' : '') + (connected && syncer.problem && syncer.problem !== 'offline' ? ' trouble' : '');
		$('sheet-state-text').textContent = !connected ? 'Not connected' : syncer.problem === 'key' ? 'Key not accepted' : syncer.problem && syncer.problem !== 'offline' ? 'Connected, but not syncing' : syncer.problem === 'offline' ? 'Connected, offline for now' : 'Sync is on';
		$('connect-status').textContent = message !== undefined ? message : connected ? $('sync-status').textContent : 'Paste in the address and key from setting up sync, then tap Save. The Guide shows how.';
	}
	function fillConnection() {
		$('sheet-url').value = connection.url;
		$('sheet-key').value = connection.key;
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
		$('sheet-url').focus();
	});
	$('connect').addEventListener('click', async () => {
		const url = $('sheet-url').value.trim(), key = $('sheet-key').value.trim();
		if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url)) { showConnection('That address doesn\u2019t look right. It starts with https://script.google.com/macros/s/ and ends with /exec.'); return; }
		if (!key) { showConnection('Paste in the key too.'); return; }
		showConnection('Checking the Sheet…');
		if (!(await syncer.checkSheet(url, key))) return showConnection('Not connected. Nothing was changed in that Sheet.');  // another tracker's Sheet, and you said no
		connection = { url, key };
		keepConnection();
		data.mergeNext = true;  // a device with its own log: keep what's newer on each side
		editingSheet = false;
		showConnection('Connecting…');
		await sync();
		showConnection(syncer.problem ? $('sync-status').textContent : 'Connected. Your CPD log is syncing.');
	});
	$('disconnect').addEventListener('click', () => {
		connection = { url: '', key: '' };
		keepConnection();
		syncer.problem = '';
		fillConnection();
		showConnection('Sync is off on this device. Your log stays here, and in what was already synced.');
		showSync();
	});
	$('copy-script').addEventListener('click', async () => {
		const button = $('copy-script');
		try {
			const text = fetch('/assets/js/projects/2026-12b/sheet-script.gs').then(r => { if (!r.ok) throw new Error(); return r.text(); });
			if (window.ClipboardItem) await navigator.clipboard.write([new ClipboardItem({ 'text/plain': text.then(t => new Blob([t], { type: 'text/plain' })) })]);
			else await navigator.clipboard.writeText(await text);
			button.textContent = 'Copied';
		} catch (e) {
			button.textContent = 'Couldn\u2019t copy';
			open('/assets/js/projects/2026-12b/sheet-script.gs', '_blank', 'noopener');
		}
		setTimeout(() => { button.textContent = 'Copy the script'; }, 2000);
	});

	function downloadCsv(entries, name) {
		const cell = v => /[",\n\r]/.test(String(v)) ? `"${String(v).replace(/"/g, '""')}"` : String(v);
		const lines = [columnNames(Sheet.COLUMNS)].concat(entries.sort((a, b) => a.date.localeCompare(b.date)).map(Sheet.row));
		const link = el('a', { href: URL.createObjectURL(new Blob(['\ufeff' + lines.map(r => r.map(cell).join(',')).join('\r\n')], { type: 'text/csv' })), download: name });
		link.click();
		setTimeout(() => URL.revokeObjectURL(link.href), 60000);
	}
	$('export').addEventListener('click', () => downloadCsv(list(), `cpd-activities-${today()}.csv`));

	// ── A full backup: everything, to carry between computers ──

	$('export-all').addEventListener('click', () => {
		const backup = { app: 'cpd-tracker', version: 1, exported: new Date().toISOString(), entries: data.entries, deleted: data.deleted, claims: data.claims, plans: data.plans, settings: data.settings, reqs: data.reqs, stamps: data.stamps };
		const link = el('a', { href: URL.createObjectURL(new Blob([JSON.stringify(backup, null, 1)], { type: 'application/json' })), download: `cpd-backup-${today()}.json` });
		link.click();
		setTimeout(() => URL.revokeObjectURL(link.href), 60000);
	});

	// What a backup would change here. For each thing, the newer of the two versions wins:
	// activities by when they were last changed or deleted, plans, claims and requirements by
	// year, and your details as a whole.
	function planImport(incoming) {
		const changes = { add: [], update: [], remove: [], plans: {}, claims: {}, reqs: {}, settings: null };
		const fields = ['date', 'end', 'title', 'org', 'location', 'lat', 'lng', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'notes'];
		const differs = (a, c) => fields.some(k => String(a[k] ?? '') !== String(c[k] ?? ''));
		const keys = new Set(Object.values(data.entries).map(entryKey));
		for (const e of Object.values(incoming.entries || {})) {
			if (!e || !e.id || !/^\d{4}-\d{2}-\d{2}$/.test(e.date || '') || !Rules.category(e.cat)) continue;
			const here = data.entries[e.id], gone = data.deleted[e.id];
			if (here) { if ((e.updated || '') > (here.updated || '') && differs(here, e)) changes.update.push(e); }
			else if (gone && gone >= (e.updated || '')) continue;  // deleted here since
			else if (!keys.has(entryKey(e))) changes.add.push(e);
		}
		for (const [id, when] of Object.entries(incoming.deleted || {})) {
			const here = data.entries[id];
			if (here && (here.updated || '') <= when) changes.remove.push(id);
		}
		for (const [y, p] of Object.entries(incoming.plans || {})) {
			const here = data.plans[y];
			if (p && (!here || (p.updated || '') > (here.updated || ''))) changes.plans[y] = p;
		}
		const byYear = (kind, theirs, ours) => {
			const st = (incoming.stamps || {})[kind] || {};
			for (const y of new Set([...Object.keys(theirs || {}), ...Object.keys(st)])) {
				const t = st[y] || '', o = data.stamps[kind][y] || '';
				if (t > o || (!t && !o && !(y in ours) && theirs[y])) changes[kind][y] = { value: (theirs || {})[y], when: t };
			}
		};
		byYear('claims', incoming.claims, data.claims);
		byYear('reqs', incoming.reqs, data.reqs);
		const s = incoming.settings || {}, sw = (incoming.stamps || {}).settings || '';
		if (sw > (data.stamps.settings || '') && JSON.stringify(s) !== JSON.stringify(data.settings)) changes.settings = { value: s, when: sw };
		else if (!data.stamps.settings && !sw && ['name', 'number', 'designation', 'joined'].some(k => s[k] && !data.settings[k])) changes.settings = { value: Object.assign({}, s, Object.fromEntries(Object.entries(data.settings).filter(([, v]) => v))), when: '' };
		changes.deleted = incoming.deleted || {};
		return changes;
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
	function applyImport(changes) {
		for (const e of changes.add.concat(changes.update)) { data.entries[e.id] = Object.assign({}, e, { credits: Rules.credits(e) }); queue({ type: 'save', id: e.id }, true); }
		for (const id of changes.remove) { delete data.entries[id]; queue({ type: 'delete', id }, true); }
		for (const [id, when] of Object.entries(changes.deleted)) if (!(data.deleted[id] >= when)) data.deleted[id] = when;
		if (Object.keys(changes.plans).length) { Object.assign(data.plans, changes.plans); queue({ type: 'plans' }, true); }
		for (const kind of ['claims', 'reqs']) {
			for (const [y, c] of Object.entries(changes[kind])) {
				if (c.value === undefined) delete data[kind][y]; else data[kind][y] = c.value;
				data.stamps[kind][y] = c.when;
			}
			if (Object.keys(changes[kind]).length) queue({ type: kind }, true);
		}
		if (changes.settings) { data.settings = Object.assign({}, changes.settings.value); data.stamps.settings = changes.settings.when; queue({ type: 'settings' }, true); }
	}

	// ── Importing ────────────────────────────────
	// APEGS's Annual Activity Tracker (.xlsx), several at once, or a CSV of activities.

	let pendingImport = null;
	const entryKey = e => [e.date, String(e.title).trim().toLowerCase(), e.cat, Rules.round(Rules.credits(e))].join('|');
	async function importFiles(files) {
		files = [...files].filter(Boolean);
		if (!files.length) return;
		showImport('Reading…');
		// This tracker's own Excel file (from Save to: Excel file): merged like a full backup
		for (const f of files.filter(f => /\.xlsx$/i.test(f.name))) {
			let b = null;
			try { b = Workbook.toBackup(await Sheet.readXlsx(await f.arrayBuffer())); } catch (e) {}
			if (!b) continue;
			const m = planImport(b), text = mergeText(m);
			if (!text) return showImport(`Everything in ${f.name} is already here, or older than what\u2019s here.`);
			pendingImport = { merge: m };
			return showImport(`From ${f.name}: ${text}.`, 'Where something was changed in both places, the newer version is kept.', true);
		}
		// A full backup from this tracker: merged on its own
		const full = files.find(f => /\.json$/i.test(f.name));
		if (full) {
			let b;
			try { b = JSON.parse(await full.text()); } catch (e) { return showImport(`${full.name} isn\u2019t a backup I can read.`); }
			if (!b || b.app !== 'cpd-tracker') return showImport(`${full.name} isn\u2019t a CPD Tracker backup.`);
			const m = planImport(b), text = mergeText(m);
			if (!text) return showImport('Everything in that backup is already here, or older than what\u2019s here.');
			pendingImport = { merge: m };
			return showImport(`From the backup of ${niceDate(String(b.exported).slice(0, 10))}: ${text}.`, 'Where something was changed in both places, the newer version is kept.', true);
		}
		const found = { entries: [], claims: {}, opening: [], settings: {}, years: new Set(), undated: 0, bad: [] };
		for (const file of files) {
			try {
				if (/\.xlsx$/i.test(file.name)) {
					const t = Sheet.fromTracker(await Sheet.readXlsx(await file.arrayBuffer()));
					found.entries.push(...t.entries); found.opening.push(...t.opening); found.undated += t.undated;
					t.years.forEach(y => found.years.add(y));
					for (const [y, c] of Object.entries(t.claims)) found.claims[y] = c;
					found.settings = Object.assign({}, t.settings, found.settings);
				} else if (/\.(csv|txt|tsv)$/i.test(file.name)) {
					for (const e of fromCsv(await file.text())) { found.entries.push(e); found.years.add(Rules.yearOf(e)); }
				} else if (/\.xls$/i.test(file.name)) found.bad.push(`${file.name} is an older Excel file. Open it in Excel or Google Sheets and save it as .xlsx first.`);
				else found.bad.push(`${file.name} isn\u2019t a file I can import.`);
			} catch (err) { found.bad.push(`${file.name}: ${err.message || 'couldn\u2019t read it.'}`); }
		}
		// Credits banked before the tracker: only for years with nothing else logged
		const have = new Set(Object.values(data.entries).map(Rules.yearOf).concat([...found.years]));
		for (const o of found.opening) if (!have.has(o.year)) found.entries.push({ date: `${o.year}-12-31`, title: `Credits earned in ${o.year}, still banked going into ${o.into}`, org: 'From the APEGS tracker', cat: o.cat, kind: `carried-${o.into}`, hours: '', credits: o.credits, ethics: false, verif: '', notes: 'Carried over from the APEGS tracker\u2019s banked credits. They only count toward ' + o.into + ' and after.' });
		// Activities from this tracker's backup are matched by ID: the newer version wins.
		// Anything else is new, unless the same activity (date, title, category, credits) is already here.
		const fields = ['date', 'end', 'title', 'org', 'location', 'cat', 'kind', 'hours', 'credits', 'ethics', 'verif', 'notes'];
		const differs = (a, b) => fields.some(k => String(a[k] ?? '') !== String(b[k] ?? ''));
		const changed = [], incoming = [];
		for (const e of found.entries) {
			const old = e.id && data.entries[e.id];
			if (!old) incoming.push(e);
			else if ((e.updated || '') > (old.updated || '') && differs(old, Object.assign({}, e, { credits: Rules.credits(e) }))) changed.push(e);
		}
		const existing = new Set(Object.values(data.entries).map(entryKey)), seen = new Set();
		const fresh = incoming.filter(e => { const k = entryKey(e); if (existing.has(k) || seen.has(k)) return false; seen.add(k); return true; });
		const dupes = found.entries.length - fresh.length - changed.length, claimYears = Object.keys(found.claims).filter(y => !data.claims[y]);
		if (!fresh.length && !changed.length && !claimYears.length) return showImport(found.bad.length ? found.bad.join(' ') : dupes ? 'Everything in that file is already here.' : 'Nothing to import was found in that file.');
		pendingImport = { entries: fresh.concat(changed), changed: changed.length, claims: Object.fromEntries(claimYears.map(y => [y, found.claims[y]])), settings: found.settings };
		const ys = fresh.map(Rules.yearOf).sort();
		const parts = [];
		if (fresh.length) parts.push(`${fresh.length === 1 ? '1 activity' : fresh.length + ' activities'} (${credits(Rules.round(fresh.reduce((n, e) => n + Rules.credits(e), 0)))})${ys.length ? `, from ${ys[0]}${ys[ys.length - 1] !== ys[0] ? ' to ' + ys[ys.length - 1] : ''}` : ''}`);
		if (changed.length) parts.push(`newer versions of ${changed.length === 1 ? '1 activity' : changed.length + ' activities'} you have here, which will replace them`);
		if (claimYears.length) parts.push(`what you claimed online for ${claimYears.join(', ')}`);
		const more = [];
		if (dupes) more.push(`${dupes} already here${found.entries.some(e => e.id) ? ' (the same or older)' : ''}, so ${dupes === 1 ? 'it\u2019s' : 'they\u2019re'} skipped.`);
		if (found.undated) more.push(`${found.undated} had no date I could read, so ${found.undated === 1 ? 'it\u2019s' : 'they\u2019re'} dated December 31 of their year, with a note.`);
		if (found.settings.name && !data.settings.name) more.push(`Your name and member number will fill in Settings.`);
		more.push(...found.bad);
		showImport(`Found ${parts.join(', and ')}.`, more.join(' '), true);
	}

	// A CSV: this tracker's own backup, or any file with Date, Activity, Category and Hours or Credits columns
	function fromCsv(text) {
		const rows = parseCsv(text);
		if (!rows.length) return [];
		const head = rows[0].map(h => h.trim().toLowerCase()), at = n => n.map(x => head.indexOf(x)).find(i => i >= 0) ?? -1;
		const ix = { id: at(['entry id']), updated: at(['updated']), logged: at(['logged']), lat: at(['latitude']), lng: at(['longitude']), date: at(['date', 'start date', 'start']), end: at(['end date', 'end']), title: at(['activity', 'completed activity', 'description', 'title']), org: at(['organizer', 'organiser', 'provider']), location: at(['location', 'place', 'city']), cat: at(['category']), kind: at(['kind']), hours: at(['hours', 'number of hours']), credits: at(['credits', 'number of credits earned']), ethics: at(['ethics']), verif: at(['verification', 'proof']), notes: at(['notes']) };
		if (ix.date < 0 || ix.title < 0 || ix.cat < 0) throw new Error('The first row needs column names, with at least Date, Activity and Category. The Guide shows how.');
		const entries = [];
		for (const r of rows.slice(1)) {
			const field = k => ix[k] < 0 ? '' : (r[ix[k]] || '').trim();
			const date = Sheet.toDate(field('date')), category = Rules.catFrom(field('cat'));
			if (!date || !category || !field('title')) continue;
			const kind = category === 'technical' ? (Sheet.kindFrom(field('kind')) || '') : '';
			const hours = Rules.toNumber(field('hours')), credits = Rules.toNumber(field('credits'));
			if (!(hours > 0) && !(credits > 0) && !(kind && !Rules.kind(kind).perHour)) continue;
			// From this tracker's own backup: its ID and when it was last changed, so it merges instead of doubling up
			const own = {};
			if (field('id')) own.id = field('id');
			if (field('updated')) own.updated = field('updated');
			if (field('logged')) own.logged = field('logged');
			const la = Rules.toNumber(field('lat')), lo = Rules.toNumber(field('lng'));
			if (field('location') && la !== '' && lo !== '' && Math.abs(la) <= 90 && Math.abs(lo) <= 180) Object.assign(own, { lat: la, lng: lo });
			entries.push({ ...own, date, end: Sheet.toDate(field('end')) || '', title: field('title'), org: field('org'), location: field('location'), cat: category, kind, hours: category === 'technical' && kind && !Rules.kind(kind).perHour ? (hours || '') : (hours || credits), credits: credits || hours, ethics: /^(yes|y|true|1|x)$/i.test(field('ethics')), verif: field('verif'), notes: field('notes') });
		}
		return entries;
	}
	function parseCsv(text) {
		text = text.replace(/^\ufeff/, '');
		const first = text.split(/\r?\n/, 1)[0], shownCount = ch => first.split(ch).length;
		const sep = [',', ';', '\t'].reduce((a, b) => shownCount(b) > shownCount(a) ? b : a);
		const rows = []; let cells = [], cell = '', quoted = false;
		for (let i = 0; i < text.length; i++) {
			const c = text[i];
			if (quoted) { if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; } else if (c === '"') quoted = false; else cell += c; }
			else if (c === '"' && cell === '') quoted = true;
			else if (c === sep) { cells.push(cell); cell = ''; }
			else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; cells.push(cell); rows.push(cells); cells = []; cell = ''; }
			else cell += c;
		}
		if (cell !== '' || cells.length) { cells.push(cell); rows.push(cells); }
		return rows.filter(r => r.some(c => c.trim() !== ''));
	}

	function showImport(text, more, ask) {
		$('import-text').textContent = text;
		$('import-more').textContent = more || '';
		$('import-go').hidden = !ask;
		$('import-cancel').textContent = ask ? 'Cancel' : 'Done';
		if (!ask) pendingImport = null;
		if (!$('import-dialog').open) $('import-dialog').showModal();
	}
	$('import-go').addEventListener('click', () => {
		if (!pendingImport) return;
		if (pendingImport.merge) {
			const text = mergeText(pendingImport.merge);
			applyImport(pendingImport.merge);
			pendingImport = null;
			keep();
			showImport(`Brought in ${text}.`, connected() ? 'It\u2019s syncing now.' : '');
			renderAll();
			if ($('member-name')) fillDetails();
			sync();
			return;
		}
		const now = new Date().toISOString();
		for (const e of pendingImport.entries) {
			const entry = Object.assign({ id: uuid(), end: '', logged: now, updated: now }, e);
			entry.credits = Rules.credits(entry);
			data.entries[entry.id] = entry;
			queue({ type: 'save', id: entry.id }, true);
		}
		const claimYears = Object.keys(pendingImport.claims);
		for (const y of claimYears) data.claims[y] = pendingImport.claims[y];
		if (claimYears.length) queue({ type: 'claims' }, true);
		if (pendingImport.settings.name && !data.settings.name) { data.settings = Object.assign({}, pendingImport.settings, data.settings, { name: pendingImport.settings.name, number: data.settings.number || pendingImport.settings.number || '' }); queue({ type: 'settings' }, true); }
		const n = pendingImport.entries.length - pendingImport.changed, u = pendingImport.changed;
		pendingImport = null;
		keep();
		showImport(`Imported ${[n ? (n === 1 ? '1 new activity' : n + ' new activities') : '', u ? `${u} updated` : ''].filter(Boolean).join(' and ')}${claimYears.length ? `, and your claims for ${claimYears.join(', ')}` : ''}.`, (connected() ? 'They\u2019re syncing now. ' : '') + 'Check each year under Reporting, and set the date you joined APEGS under User if you haven\u2019t.');
		renderAll();
		sync();
	});
	$('import-cancel').addEventListener('click', () => { pendingImport = null; $('import-dialog').close(); });
	$('import-pick').addEventListener('click', () => $('import-file').click());
	$('import-file').addEventListener('change', () => { importFiles($('import-file').files); $('import-file').value = ''; });

	// Dropping files anywhere on the page
	let drags = 0;
	const hasFile = e => [...(e.dataTransfer && e.dataTransfer.types || [])].includes('Files');
	addEventListener('dragenter', e => { if (!hasFile(e)) return; e.preventDefault(); drags++; document.querySelectorAll('dialog[open]').forEach(d => d.close()); $('drop-zone').hidden = false; });
	addEventListener('dragover', e => { if (hasFile(e)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } });
	addEventListener('dragleave', e => { if (!hasFile(e)) return; if (--drags <= 0) { drags = 0; $('drop-zone').hidden = true; } });
	addEventListener('drop', e => { if (!hasFile(e)) return; e.preventDefault(); drags = 0; $('drop-zone').hidden = true; importFiles(e.dataTransfer.files); });

	// ── Starting up ──────────────────────────────

	function renderAll() {
		$('print-sheet').replaceChildren();
		if ($('user').open && !editingDetails) fillDetails();
		renderYearSelect();
		if (view() === 'log') renderLogSummary();
		if (view() === 'history') renderHistory();
		if (view() === 'years') renderYears();
	}
	$('date').max = $('end-date').max = '9999-12-31';  // future dates are fine for planned courses; the year view counts by date
	clearForm();
	showView();  // the tab you were on, if the page was refreshed
	showSync();
	sync();
	addEventListener('online', sync);
	document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - data.lastSync > 60000) sync(); });
})();
