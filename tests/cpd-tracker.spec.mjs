// The CPD Tracker's tests: the checks every tracker shares, then its own
import { test, expect, trackerTests, stored, PICKERS, saveTo, fileBytes, putFile, sheet, connect } from './.site/tests/kit/common.mjs';

async function add(page, title, { date, cat = 0, hours = 2, ethics = false } = {}) {
	await page.click('label:has(input[value="log"])');
	if (date) await page.fill('#date', date);
	await page.fill('#title', title);
	await page.evaluate(i => { const r = document.querySelectorAll('[name=category]')[i]; r.checked = true; r.dispatchEvent(new Event('change', { bubbles: true })); }, cat);
	await page.fill('#hours', String(hours));
	if (ethics) await page.check('#ethics', { force: true });
	await page.click('#save');
	await expect(page.locator('#toast-text')).toContainText(/Added|Changes saved/);
}
const titles = async page => Object.values((await stored(page, 'cpd-tracker'))?.entries || {}).map(e => e.title);

const open = async page => { await page.click('label:has(input[value="history"])'); await page.locator('main button[aria-label^="Edit "]:visible').first().click(); };

trackerTests({ name: 'CPD Tracker', store: 'cpd-tracker', tab: 'Activities', backup: 'own', add, labels: titles, open });

test.describe('CPD Tracker', () => {
	test('the backup from the reminder imports on another device', async ({ page, device }) => {
		await page.goto('./');
		await add(page, 'From the reminder');
		const [file] = await Promise.all([page.waitForEvent('download'), page.evaluate(() => Safety.download())]);
		const other = await device();
		await other.goto('./');
		await other.setInputFiles('#import-file', await file.path().then(async path => ({ name: file.suggestedFilename(), mimeType: 'application/json', buffer: await (await import('node:fs/promises')).readFile(path) })));
		await other.locator('dialog[open]').getByRole('button', { name: /^(Import|Add)/ }).click();
		await expect.poll(() => titles(other)).toContain('From the reminder');
	});

	test('a full backup merges into another device', async ({ page, device }) => {
		await page.goto('./');
		await add(page, 'Ethics module', { ethics: true });
		await page.click('#open-settings');
		const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#export-all')]);
		const other = await device();
		await other.goto('./');
		await other.click('#open-settings');
		const file = test.info().outputPath(dl.suggestedFilename());  // keeps its name: the tracker goes by .json
		await dl.saveAs(file);
		await other.setInputFiles('#import-file', file);
		await other.click('#import-go');
		await expect.poll(() => titles(other)).toContain('Ethics module');
	});

	test('the first year is prorated from the date joined', async ({ page }) => {
		await page.goto('./');
		await page.click('#open-user');
		await page.fill('#member-joined', '2021-09-14');
		await page.click('#save-details');
		await expect(page.locator('#details-status')).toContainText('In 2021 you needed 27.0 credits');
	});

	test('years before 2024 record what was reported', async ({ page }) => {
		await page.goto('./');
		await page.click('#open-user');
		await page.fill('#member-joined', '2021-09-14');
		await page.click('#save-details');
		await page.click('#user [data-close]');
		await page.click('label:has(input[value="years"])');
		await page.selectOption('#year', '2021');
		const box = page.locator('.reported .claim-input');
		await box.nth(0).fill('20');  // Professional Practice, Formal and Informal: 3 categories
		await box.nth(1).fill('7');
		await box.nth(2).fill('5');
		await page.click('.reported tbody th label');
		await page.click('text=Save as reported');
		await expect(page.locator('.year-status')).toContainText('Requirements met');
	});

	test('a 2024+ year can be entered by hand, with the ethics hour', async ({ page }) => {
		await page.goto('./');
		await page.click('#open-user');
		await page.fill('#member-joined', '2021-09-14');  // so 2025 is in the year list
		await page.click('#save-details');
		await page.click('#user [data-close]');
		await page.click('label:has(input[value="years"])');
		await page.selectOption('#year', '2025');
		await page.click('text=Enter manually');
		await page.fill('input[aria-label="Formal from 2025"]', '15');
		await page.fill('input[aria-label="Informal from 2025"]', '20');
		await page.check('#claim-ethics', { force: true });
		await page.click('text=Save claim');
		await expect(page.locator('.year-status')).toContainText('Requirements met');
	});

	test('the bin in the table asks first too', async ({ page }) => {
		await page.goto('./');
		await add(page, 'Delete me');
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[value="table"])');
		await page.locator('tr[data-id] .tools button').nth(1).click();
		await page.click('#ask-no');
		expect(await titles(page)).toContain('Delete me');
		await page.locator('tr[data-id] .tools button').nth(1).click();
		await page.click('#ask-yes');
		await expect.poll(() => titles(page)).not.toContain('Delete me');
		await page.click('#toast-undo');
		await expect.poll(() => titles(page)).toContain('Delete me');
	});

	test('Clear asks first', async ({ page }) => {
		await page.goto('./');
		await page.fill('#title', 'Half typed');
		await page.click('#clear-form');
		await page.click('#ask-no');
		await expect(page.locator('#title')).toHaveValue('Half typed');
		await page.click('#clear-form');
		await page.click('#ask-yes');
		await expect(page.locator('#title')).toHaveValue('');
	});

	test('the printout has the year\u2019s activities', async ({ page }) => {
		await page.addInitScript(() => { window.print = () => {}; });
		await page.goto('./');
		await add(page, 'Printed course');
		await page.click('label:has(input[value="years"])');
		await page.click('#print');
		await expect(page.locator('#print-sheet')).toContainText('Printed course');
	});

	test('saves to an Excel file, which another computer can use', async ({ page, device }) => {
		await page.context().addInitScript(PICKERS);
		await page.goto('./');
		await saveTo(page, 'file:xlsx', 'new');
		await add(page, 'Excel course');
		await expect.poll(async () => (await stored(page, 'cpd-tracker')).queue.length).toBe(0);  // written to the file
		await expect(page.locator('#sync-status')).toContainText('Saved to cpd-tracker.xlsx');
		const file = await fileBytes(page);
		expect(Buffer.from(file.data).subarray(0, 2).toString()).toBe('PK');  // a real .xlsx (a zip)
		const other = await device();
		await other.context().addInitScript(PICKERS);
		await other.goto('./');
		await putFile(other, file);
		await saveTo(other, 'file:xlsx', 'open');
		await expect.poll(() => titles(other)).toContain('Excel course');
	});

	test('Excel chosen before the update stays chosen', async ({ page }) => {
		await page.addInitScript(() => { if (!localStorage.getItem('kept:cpd-tracker')) localStorage.setItem('cpd-tracker', JSON.stringify({ entries: {}, queue: [], store: 'file' })); });
		await page.goto('./');
		await page.click('#open-settings');
		await expect(page.locator('input[name=sync-store][value="file:xlsx"]')).toBeChecked();
	});

	test('an evidence link opens from both views', async ({ page }) => {
		await page.goto('./');
		await page.fill('#title', 'Linked course');
		await page.evaluate(() => { const r = document.querySelector('[name=category]'); r.checked = true; r.dispatchEvent(new Event('change', { bubbles: true })); });
		await page.fill('#hours', '3');
		await page.fill('#evidence', 'Certificate');
		await page.fill('#evidence-link', 'drive.google.com/file/d/abc/view');  // https:// added
		await page.click('#save');
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[name=layout][value="list"])');
		const words = page.locator('article.activity a', { hasText: 'Certificate' });
		await expect(words).toHaveAttribute('href', 'https://drive.google.com/file/d/abc/view');
		await expect(words).toHaveAttribute('target', '_blank');
		await page.click('label:has(input[value="table"])');
		await expect(page.locator('.table-body-wrap .tools a.icon-btn')).toHaveAttribute('href', 'https://drive.google.com/file/d/abc/view');
	});

	test('tapping an organizer or category filters Detailed, and Clear filter shows all', async ({ page }) => {
		await page.goto('./');
		for (const [title, org, cat] of [['Ethics module', 'APEGS', 0], ['Core logging', 'SGS', 0], ['Webinar', 'APEGS', 3]]) {
			await page.fill('#title', title); await page.fill('#organizer', org);
			await page.evaluate(i => { const r = document.querySelectorAll('[name=category]')[i]; r.checked = true; r.dispatchEvent(new Event('change', { bubbles: true })); }, cat);
			await page.fill('#hours', '1.25'); await page.click('#save');
		}
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[name=layout][value="list"])');
		await page.locator('article.activity button.filter-link', { hasText: 'APEGS' }).first().click();
		await expect(page.locator('#found')).toContainText('2 activities, 2.5 credits');  // one decimal place
		await page.click('#found .clear-filter');
		await expect(page.locator('article.activity')).toHaveCount(3);
		await page.locator('article.activity button.tag', { hasText: 'Informal' }).first().click();
		await expect(page.locator('article.activity')).toHaveCount(1);
	});

	test('next year can be opened to plan ahead', async ({ page }) => {
		const next = String(new Date().getFullYear() + 1);
		await page.goto('./');
		await page.click('label:has(input[value="years"])');
		await page.selectOption('#year', next);
		await expect(page.locator('.year-status')).toContainText(`Starts January 1, ${next}`);
		await expect(page.locator('#plan-area')).toBeVisible();  // the plan can be started
	});
	test('on a phone, the Year box sits beside the title, and the pinned tabs stay pinned', async ({ page }) => {
		await page.setViewportSize({ width: 390, height: 700 });
		await page.goto('./');
		// Beside the title, at the right, with no "Year" heading showing; not part of the pinned tabs
		await expect(page.locator('#title-row #year')).toBeVisible();
		await expect(page.locator('#year-label')).toHaveClass(/visually-hidden/);
		await expect(page.locator('.top-row #year')).toHaveCount(0);
		const [title, year] = [await page.locator('#title-row h1').boundingBox(), await page.locator('#year').boundingBox()];
		expect(Math.abs((title.y + title.height / 2) - (year.y + year.height / 2))).toBeLessThan(4);
		expect(year.x + year.width).toBeGreaterThan(390 - 40);
		// On a computer it's back beside the tabs, with its heading
		await page.setViewportSize({ width: 1200, height: 800 });
		await expect(page.locator('.top-row #year')).toBeVisible();
		await expect(page.locator('#year-label')).toBeVisible();
		await page.setViewportSize({ width: 390, height: 700 });
		for (let i = 0; i < 6; i++) await add(page, 'Course ' + i);
		await page.click('label:has(input[value="history"])');
		// At the top the page can bounce, so pulling down to refresh works
		const bounce = () => page.evaluate(() => getComputedStyle(document.documentElement).overscrollBehaviorY);
		await page.evaluate(() => scrollTo(0, 0));
		await expect.poll(bounce).toBe('auto');
		await page.evaluate(() => scrollTo(0, 600));
		await expect(page.locator('.top-row')).toHaveClass(/stuck/);
		// Scrolled down it doesn't bounce past the end, which on an iPhone drags the pinned bars off the top
		await expect.poll(bounce).toBe('none');
		// If it does bounce anyway, carrying the bars up a little, they still count as pinned
		await page.evaluate(() => { scrollTo(0, document.documentElement.scrollHeight); document.querySelector('main').style.transform = 'translateY(-40px)'; dispatchEvent(new Event('scroll')); });
		await page.waitForTimeout(200);
		await expect(page.locator('.top-row')).toHaveClass(/stuck/);
		await page.evaluate(() => { document.querySelector('main').style.transform = ''; });
	});

	test('on a phone, the table headings stay over their columns as the rows scroll sideways', async ({ page }) => {
		await page.setViewportSize({ width: 390, height: 700 });
		await page.goto('./');
		await add(page, 'Core logging');
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[name=layout][value="table"])');
		const section = page.locator('.table-section').first();
		const gap = () => section.evaluate(s => {
			const th = s.querySelectorAll('.table-head-wrap th')[3], td = s.querySelector('.table-body-wrap tr').children[3];
			return Math.round(th.getBoundingClientRect().left - td.getBoundingClientRect().left);
		});
		expect(await gap()).toBe(0);
		await section.locator('.table-body-wrap').evaluate(w => { w.scrollLeft = 300; });
		await expect.poll(gap).toBe(0);
		await section.locator('.table-body-wrap').evaluate(w => { w.scrollLeft = 10000; });  // all the way
		await expect.poll(gap).toBe(0);
	});
	test('the Table starts newest first, and a heading sorts by its column', async ({ page }) => {
		await page.goto('./');
		const y = new Date().getFullYear();
		await add(page, 'Beta course', { date: `${y}-02-01`, hours: 5 });
		await add(page, 'Alpha course', { date: `${y}-03-01`, hours: 1 });
		await add(page, 'Gamma course', { date: `${y}-01-01`, hours: 3 });
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[name=layout][value="table"])');
		const table = page.locator('.table-section').first();
		const titles = () => table.locator('.table-body-wrap tbody tr:not(.total) td:first-child').evaluateAll(cells => cells.map(c => c.lastChild.textContent));
		await expect.poll(titles).toEqual(['Alpha course', 'Beta course', 'Gamma course']);  // newest first
		await expect(table.locator('th[aria-sort]')).toHaveText('Date');
		await table.getByRole('button', { name: 'Activity' }).click();
		await expect.poll(titles).toEqual(['Alpha course', 'Beta course', 'Gamma course']);  // A to Z
		await table.getByRole('button', { name: 'Activity' }).click();
		await expect.poll(titles).toEqual(['Gamma course', 'Beta course', 'Alpha course']);  // Z to A
		await table.getByRole('button', { name: 'Hours' }).click();
		await expect.poll(titles).toEqual(['Beta course', 'Gamma course', 'Alpha course']);  // most first
		await expect(table.locator('th[aria-sort]')).toHaveText('Hours');
		await expect(page.locator('#view-history')).not.toContainText('Laid out like');
		await expect(page.locator('#table-body p').last()).toHaveText('* verifiable');
	});
	test('on a phone, sorting a table keeps its place, across and down', async ({ page }) => {
		await page.setViewportSize({ width: 390, height: 700 });
		await page.goto('./');
		const y = new Date().getFullYear();
		for (let i = 0; i < 8; i++) await add(page, 'Course ' + i, { date: `${y}-0${i + 1}-01`, hours: i + 1 });
		await page.click('label:has(input[value="history"])');
		await page.click('label:has(input[name=layout][value="table"])');
		const section = page.locator('.table-section').first(), rows = section.locator('.table-body-wrap');
		await rows.evaluate(w => { w.scrollLeft = 200; });
		await page.evaluate(() => scrollTo(0, 300));
		const down = await page.evaluate(() => scrollY);
		await section.getByRole('button', { name: 'Hours' }).click();
		await expect(section.locator('th[aria-sort]')).toHaveText('Hours');
		expect(await rows.evaluate(w => w.scrollLeft)).toBe(200);
		expect(await page.evaluate(() => scrollY)).toBe(down);
		// and the headings are still over their columns
		await expect.poll(() => section.evaluate(s => {
			const th = s.querySelectorAll('.table-head-wrap th')[3], td = s.querySelector('.table-body-wrap tr').children[3];
			return Math.round(th.getBoundingClientRect().left - td.getBoundingClientRect().left);
		})).toBe(0);
	});
	test('your User details sync to your other devices, both ways', async ({ page, device }) => {
		await sheet.reset();
		const key = await sheet.key();
		await page.goto('./');
		await connect(page, key);
		await page.click('#open-user');
		if (await page.locator('#edit-details').isVisible() && await page.locator('#member-name').isDisabled()) await page.click('#edit-details');
		await page.fill('#member-name', 'Pat Example');
		await page.fill('#member-number', '12345');
		await page.click('#save-details');
		await expect.poll(async () => JSON.stringify(await sheet.dump()), { timeout: 15000 }).toContain('Pat Example');
		// A second device gets them when it connects
		const other = await device();
		await other.goto('./');
		await connect(other, key);
		await other.click('#open-user');
		await expect(other.locator('#member-name')).toHaveValue('Pat Example');
		await expect(other.locator('#member-number')).toHaveValue('12345');
		// A change there reaches the first device
		await other.click('#edit-details');
		await other.fill('#member-number', '67890');
		await other.click('#save-details');
		await expect.poll(async () => JSON.stringify(await sheet.dump()), { timeout: 15000 }).toContain('67890');
		await page.reload();
		await expect.poll(async () => { await page.click('#open-user'); const v = await page.locator('#member-number').inputValue(); await page.locator('#user [data-close]').click(); return v; }, { timeout: 15000 }).toBe('67890');
	});
});
