// ═════════════════════════════════════════════
// The APEGS CPD Program's rules, as data: categories, credits, requirements,
// banking and what to claim. Nothing here touches the page.
// From the CPD Program document, January 2026 (revision 8).
// ═════════════════════════════════════════════
const R = (function () {
	const CATS = [
		{ id: 'formal', name: 'Formal Activity', short: 'Formal', verifiable: true, hint: 'Structured courses, webinars, training and university classes, with proof of completion. 1 hour = 1 credit.' },
		{ id: 'presenting', name: 'Presenting', short: 'Presenting', verifiable: true, hint: 'Technical or professional presentations outside your normal job. Only the time presenting counts: 1 hour = 1 credit.' },
		{ id: 'technical', name: 'Technical Publications, Patents and Codes', short: 'Publications', verifiable: true, hint: 'Published papers, reports, patents, peer reviews and codes committee work. Credits depend on what it is.' },
		{ id: 'informal', name: 'Informal Activity', short: 'Informal', verifiable: false, hint: 'Reading, self-study, learning software, podcasts, conferences and talks you attend. 1 hour = 1 credit.' },
		{ id: 'participation', name: 'Participation', short: 'Participation', verifiable: false, hint: 'Mentoring, networking, committees, outreach and community service. 1 hour = 1 credit.' },
	];
	const cat = id => CATS.find(c => c.id === id);

	// The program from 2019 (the first year reporting was required) to 2023: 80 credits a year from at least 3 of six
	// categories, each with a yearly maximum, plus an hour of verifiable ethics (March 2021 program document).
	// For those years you record what you reported; they don't bank into 2024 onwards.
	const OLD_UNTIL = 2023, FIRST_REQUIRED = 2019;  // CPD reporting became required for the 2019 year
	const isOld = y => Number(y) <= OLD_UNTIL;
	const OLD_CATS = [
		{ id: 'practice', name: 'Professional Practice', max: 50 },
		{ id: 'formal', name: 'Formal Activity', max: 30 },
		{ id: 'informal', name: 'Informal Activity', max: 30 },
		{ id: 'participation', name: 'Participation', max: 20 },
		{ id: 'presenting', name: 'Presentations', max: 20 },
		{ id: 'technical', name: 'Contributions to Knowledge', max: 30 },
	];
	const OLD_FIRST_YEAR = { 12: 80, 11: 73, 10: 67, 9: 60, 8: 53, 7: 47, 6: 40, 5: 33, 4: 27, 3: 20, 2: 13, 1: 0 };
	// Category names in the Claims tab, either program's
	const anyCatFrom = name => /^professional practice/i.test(String(name || '').trim()) ? 'practice' : /^ethics training$/i.test(String(name || '').trim()) ? 'ethics' : catFrom(name);
	// What a reported old year adds up to: each category up to its maximum
	function oldTotals(rep) {
		rep = rep || {};
		let total = 0, categories = 0;
		for (const c of OLD_CATS) { const v = num(rep[c.id]) || 0; if (v > 0) { categories++; total += Math.min(v, c.max); } }
		return { total: round(total), categories, ethics: !!rep.ethics };
	}
	// Older trackers used other names; anything that starts like one of these is that category
	function catFrom(text) {
		const s = String(text || '').toLowerCase().trim();
		if (!s) return '';
		if (/^formal|ethics/.test(s)) return 'formal';
		if (/^present/.test(s)) return 'presenting';
		if (/^technical|^contribution|publication|patent/.test(s)) return 'technical';
		if (/^informal/.test(s)) return 'informal';
		if (/^participat/.test(s)) return 'participation';
		return '';
	}

	// Technical Publications, Patents and Codes: credits for each kind (section 3.3.1(c))
	const KINDS = [
		{ id: 'codes', name: 'Codes and standards committee work', perHour: true },
		{ id: 'journal', name: 'Paper in a peer-reviewed journal', credits: 6 },
		{ id: 'proceedings', name: 'Peer-reviewed conference proceedings paper', credits: 6 },
		{ id: 'qp', name: 'Qualified Person on a 43-101 or 53-101 report', credits: 6 },
		{ id: 'chapter', name: 'Technical textbook chapter', credits: 6 },
		{ id: 'textbook', name: 'Technical textbook', credits: 24, cap: 12 },
		{ id: 'article', name: 'Article in a non-reviewed journal', credits: 3 },
		{ id: 'patent', name: 'Registered patent', credits: 6, cap: 6 },
		{ id: 'review', name: 'Peer review of a journal or textbook', credits: 2 },
		{ id: 'thesis', name: 'Master\u2019s or doctoral thesis (once)', credits: 12 },
	];
	const kind = id => KINDS.find(k => k.id === id);
	// Credits banked before this tracker, from APEGS's tracker: "carried-2026" means still banked going into 2026
	const carriedFor = e => { const m = String(e.kind || '').match(/^carried-(\d{4})$/); return m ? Number(m[1]) : 0; };

	const num = v => { const n = parseFloat(String(v ?? '').replace(',', '.')); return Number.isFinite(n) ? n : ''; };
	const round = n => Math.round(n * 100) / 100;
	const fmt = n => { n = round(n || 0); return String(n); };
	const yearOf = e => Number(String(e.date).slice(0, 4));

	// Credits for one activity: hours, or the fixed credits for a publication
	function credits(e) {
		if (carriedFor(e)) return num(e.credits) || num(e.hours) || 0;
		if (e.cat === 'technical' && e.kind && kind(e.kind) && !kind(e.kind).perHour) return kind(e.kind).credits;
		if (e.cat === 'technical' && !e.kind) return num(e.credits) || 0;  // imported, kind unknown
		return num(e.hours) || 0;
	}

	// ── What's needed in a year ──────────────────

	// A first year counts the months as a member (section 4.5, table 4)
	const FIRST_YEAR = { 12: [30, 12], 11: [25, 10], 10: [25, 10], 9: [20, 8], 8: [20, 8], 7: [15, 6], 6: [15, 6], 5: [10, 4], 4: [10, 4], 3: [5, 2], 2: [5, 2], 1: [0, 0] };
	function monthsInFirstYear(joined) {
		const [, m, d] = joined.split('-').map(Number);
		if (m === 12) return 1;
		return 12 - m + (d <= 15 ? 1 : 0);
	}
	// settings: { joined }, overrides: { [year]: { credits, verifiable, categories, ethics, reason } }
	function requirement(year, settings, overrides) {
		const joined = settings && /^\d{4}-\d{2}-\d{2}$/.test(settings.joined || '') ? settings.joined : '';
		const start = joined ? Number(joined.slice(0, 4)) : 0;
		let r = { member: true, credits: 30, verifiable: 12, categories: 2, ethics: true, why: '' };
		if (start && year < start) return { member: false, credits: 0, verifiable: 0, categories: 0, ethics: false, why: 'Before you joined APEGS.' };
		if (year < FIRST_REQUIRED) return { member: false, credits: 0, verifiable: 0, categories: 0, ethics: false, why: `APEGS didn't require CPD reporting before ${FIRST_REQUIRED}.` };
		if (isOld(year)) {
			r = { member: true, old: true, credits: 80, verifiable: 0, categories: 3, ethics: true, why: 'The CPD program before 2024.' };
			if (start && year === start) {
				const months = monthsInFirstYear(joined);
				r = Object.assign(r, { credits: OLD_FIRST_YEAR[months], categories: months === 1 ? 0 : 3, why: `The CPD program before 2024. Your first year: ${months} month${months === 1 ? '' : 's'} as a member.` });
			}
		} else if (start && year === start) {
			const months = monthsInFirstYear(joined), [c, v] = FIRST_YEAR[months];
			r = { member: true, credits: c, verifiable: v, categories: months === 1 ? 0 : 2, ethics: true, why: `Your first year: ${months} month${months === 1 ? '' : 's'} as a member.` };
		}
		const o = overrides && overrides[year];
		if (o) r = { member: true, old: r.old, credits: num(o.credits) === '' ? r.credits : num(o.credits), verifiable: num(o.verifiable) === '' ? r.verifiable : num(o.verifiable), categories: num(o.categories) === '' ? r.categories : num(o.categories), ethics: o.ethics !== false, why: o.reason || 'Changed for this year.' };
		return r;
	}

	// ── Earned ───────────────────────────────────

	// Credits earned in each year and category, with yearly caps on textbooks and patents
	function earned(entries) {
		const out = {}, capped = {};
		for (const e of entries) {
			const y = yearOf(e);
			if (!y) continue;
			out[y] = out[y] || {};
			let c = credits(e);
			const k = e.cat === 'technical' && kind(e.kind);
			if (k && k.cap) {
				const key = y + k.id, used = capped[key] || 0;
				c = Math.max(0, Math.min(c, k.cap - used));
				capped[key] = used + c;
			}
			out[y][e.cat] = round((out[y][e.cat] || 0) + c);
		}
		return out;
	}
	const ethicsHours = (entries, y) => round(entries.filter(e => e.ethics && yearOf(e) === y && cat(e.cat) && cat(e.cat).verifiable).reduce((n, e) => n + (num(e.hours) || 0), 0));

	// ── Claims and the bank ──────────────────────
	// You report only what you need each year, and bank the rest for up to two years (section 4.4).
	// A claim is { [fromYear]: { [category]: credits } } for one reporting year.

	// A claim can also hold ethics: 1 (you reported your ethics hour), which isn't credits in a category
	const sumClaim = (claim, test) => round(Object.values(claim).reduce((n, cats) => n + Object.entries(cats).reduce((m, [c, v]) => m + (c !== 'ethics' && test(c) ? v : 0), 0), 0));
	const claimTotals = claim => {
		const byCat = {};
		for (const cats of Object.values(claim)) for (const [c, v] of Object.entries(cats)) if (v > 0 && c !== 'ethics') byCat[c] = round((byCat[c] || 0) + v);
		return { total: sumClaim(claim, () => true), verifiable: sumClaim(claim, c => cat(c) && cat(c).verifiable), categories: Object.keys(byCat).length, byCat };
	};

	// What to claim: the oldest credits first, so the fewest expire. Verifiable credits go toward
	// the verifiable minimum; past that, other credits are used first, to keep verifiable ones banked.
	function suggest(req, avail, year) {
		const claim = {}, years = [year - 2, year - 1, year];
		const left = {};
		for (const y of years) left[y] = Object.assign({}, avail[y] || {});
		const take = (y, c, want) => {
			const n = round(Math.min(want, left[y][c] || 0));
			if (n <= 0) return 0;
			left[y][c] = round(left[y][c] - n);
			claim[y] = claim[y] || {};
			claim[y][c] = round((claim[y][c] || 0) + n);
			return n;
		};
		const ver = CATS.filter(c => c.verifiable).map(c => c.id), non = CATS.filter(c => !c.verifiable).map(c => c.id);
		let got = 0, gotV = 0;
		for (const y of years) for (const c of ver) if (gotV < req.verifiable) { const n = take(y, c, req.verifiable - gotV); gotV += n; got += n; }
		for (const y of years) for (const c of non.concat(ver)) if (got < req.credits) got += take(y, c, req.credits - got);
		// Enough categories: swap in a credit from another category, taken from the biggest one
		for (let guard = 0; claimTotals(claim).categories < req.categories && guard < 5; guard++) {
			const t = claimTotals(claim), unused = CATS.map(c => c.id).filter(c => !t.byCat[c]);
			let added = 0;
			for (const y of years) for (const c of unused) if (!added) added = take(y, c, 1);
			if (!added) break;
			// give back the same amount from the newest credits of the biggest category, without dropping below the verifiable minimum
			const big = Object.entries(claimTotals(claim).byCat).sort((a, b) => b[1] - a[1]).map(x => x[0]);
			let back = added;
			for (const c of big) for (const y of years.slice().reverse()) {
				if (back <= 0 || !(claim[y] && claim[y][c])) continue;
				if (cat(c).verifiable && claimTotals(claim).verifiable - Math.min(back, claim[y][c]) < req.verifiable) continue;
				if (claimTotals(claim).total - back < req.credits) { back = 0; continue; }
				const n = Math.min(back, claim[y][c]);
				claim[y][c] = round(claim[y][c] - n); left[y][c] = round((left[y][c] || 0) + n); back = round(back - n);
				if (!claim[y][c]) delete claim[y][c];
			}
		}
		for (const y of Object.keys(claim)) if (!Object.keys(claim[y]).length) delete claim[y];
		return claim;
	}

	// Every year in order: what's claimed (recorded, or suggested where nothing is recorded),
	// what's left in the bank, and what expires. recorded: { [year]: claim }
	function ledger(entries, settings, overrides, recorded, upTo) {
		const carried = entries.filter(carriedFor);
		entries = entries.filter(e => !carriedFor(e));
		const E = earned(entries);
		const shown = earned(entries.concat(carried));  // what each year earned, including carried credits
		const joined = settings && settings.joined ? Number(String(settings.joined).slice(0, 4)) : 0;
		const firstData = Math.min(...Object.keys(shown).map(Number).concat(Object.keys(recorded || {}).map(Number)).concat([upTo]));
		const first = joined || firstData;
		const left = {};  // credits earned and not yet claimed: left[year][cat]
		const years = {};
		const firstAll = Math.min(first, firstData, ...carried.map(yearOf));
		for (let y = firstAll; y <= upTo; y++) {
			left[y] = Object.assign({}, E[y] || {});
			// Carried credits join the bank in the year they were still banked going into
			for (const e of carried) if (carriedFor(e) === y) { const fy = yearOf(e); left[fy] = left[fy] || {}; left[fy][e.cat] = round((left[fy][e.cat] || 0) + credits(e)); }
			const req = requirement(y, settings, overrides);
			const same = fy => isOld(fy) === isOld(y);  // credits never cross between the two programs
			if (req.old) {
				const rep = (recorded && recorded[y] && recorded[y][y]) || {}, t = oldTotals(rep), eh = ethicsHours(entries, y), has = Object.keys(rep).length > 0;
				years[y] = {
					year: y, req, old: true, reported: rep, recorded: has, earned: shown[y] || {}, earnedTotal: round(Object.values(shown[y] || {}).reduce((a, b) => a + b, 0)), carried: false, avail: {}, claim: {}, over: [], expiring: {}, bank: {},
					totals: { total: t.total, verifiable: 0, categories: t.categories }, ethicsHours: Math.max(eh, t.ethics ? 1 : 0),
					met: { credits: t.total >= req.credits - 0.001, verifiable: true, categories: t.categories >= req.categories, ethics: !req.ethics || t.ethics || eh >= 1 },
				};
				continue;
			}
			const avail = {};
			for (const fy of [y - 2, y - 1, y]) if (left[fy] && same(fy)) avail[fy] = Object.assign({}, left[fy]);
			const rec = recorded && recorded[y];
			const claim = rec ? rec : (req.member ? suggest(req, avail, y) : {});
			const over = [];
			for (const [fy, cats] of Object.entries(claim)) for (const [c, v] of Object.entries(cats)) {
				if (c === 'ethics') continue;
				const have = (left[fy] && left[fy][c]) || 0;
				if (v > have + 0.001) over.push({ year: Number(fy), cat: c, by: round(v - have) });
				if (left[fy]) left[fy][c] = round(Math.max(0, have - v));
			}
			const t = claimTotals(claim), ethicsTicked = !!(rec && rec[y] && rec[y].ethics), eh = Math.max(ethicsHours(entries, y), ethicsTicked ? 1 : 0);
			const expiring = {};
			if (left[y - 2] && same(y - 2)) for (const [c, v] of Object.entries(left[y - 2])) if (v > 0) expiring[c] = v;
			const bank = {};
			for (const fy of [y - 1, y]) if (left[fy] && same(fy)) for (const [c, v] of Object.entries(left[fy])) if (v > 0) { bank[fy] = bank[fy] || {}; bank[fy][c] = v; }
			years[y] = {
				year: y, req, earned: shown[y] || {}, earnedTotal: round(Object.values(shown[y] || {}).reduce((a, b) => a + b, 0)), carried: carried.filter(e => yearOf(e) === y).length > 0, avail, claim, recorded: !!rec, totals: t, ethicsHours: eh, over,
				met: { credits: t.total >= req.credits - 0.001, verifiable: t.verifiable >= req.verifiable - 0.001, categories: t.categories >= req.categories, ethics: !req.ethics || eh >= 1 || ethicsTicked },
				expiring, bank,
			};
		}
		return years;
	}

	return { OLD_UNTIL, OLD_CATS, isOld, oldTotals, anyCatFrom, carriedFor, CATS, KINDS, cat, kind, catFrom, num, round, fmt, credits, requirement, monthsInFirstYear, earned, ethicsHours, suggest, ledger, claimTotals, yearOf };
})();
