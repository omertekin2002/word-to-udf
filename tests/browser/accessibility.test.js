/**
 * Accessibility check: run axe-core against the real page in headless Chromium, in each
 * state the choose → convert → read the notes → download loop goes through, for WCAG 2.0,
 * 2.1 and 2.2 A and AA and axe's best practices. Also checks the page's heading outline.
 *
 * axe-core is a dev dependency only: it is evaluated into the page through the DevTools
 * protocol, so the page's CSP stays as it is and the site loads nothing new.
 *
 * Needs a Playwright Chromium (`bunx playwright install chromium`); run with `bun run test:browser`.
 */

const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const JSZip = require('jszip');
const { chromium } = require('playwright');
const { buildDocx } = require('../helpers');
const { petitions } = require('../fixtures/petitions');
const { startServer } = require('./server');

const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const STEP_TIMEOUT = 15000;
const AXE_TAGS = ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'wcag22aa', 'best-practice'];

let server;
let browser;
let origin;
let axeSource;

before(async () => {
    axeSource = await fs.readFile(require.resolve('axe-core/axe.min.js'), 'utf8');
    server = await startServer();
    origin = `http://127.0.0.1:${server.address().port}`;
    browser = await chromium.launch();
});

after(async () => {
    await browser?.close();
    if (server) await new Promise(resolve => server.close(resolve));
});

/**
 * Open the page in a fresh context; it closes when the test ends.
 * @param {import('node:test').TestContext} t
 * @param {{ width: number, height: number }} [viewport]
 */
async function openPage(t, viewport = { width: 1280, height: 900 }) {
    const context = await browser.newContext({ viewport });
    t.after(() => context.close());
    const page = await context.newPage();
    page.setDefaultTimeout(STEP_TIMEOUT);
    const cspViolations = [];
    await page.exposeFunction('reportCspViolation', violation => cspViolations.push(violation));
    await page.addInitScript(() => {
        document.addEventListener('securitypolicyviolation', event => {
            window.reportCspViolation(`${event.violatedDirective} blocked ${event.blockedURI || 'inline'}`);
        });
    });
    await page.goto(`${origin}/index.html`, { waitUntil: 'load' });
    return { page, cspViolations };
}

/**
 * Run axe-core on the page as it stands and fail with every violation's rule, impact and targets.
 * @param {import('playwright').Page} page
 * @param {string} state - names the page state in the failure message
 */
async function assertNoViolations(page, state) {
    // Through Runtime.evaluate, which the page's CSP doesn't apply to
    if (!await page.evaluate(() => typeof window.axe === 'object')) await page.evaluate(axeSource);
    const violations = await page.evaluate(tags => window.axe.run(document, {
        runOnly: { type: 'tag', values: tags },
        resultTypes: ['violations']
    }).then(results => results.violations.map(v => ({
        id: v.id,
        impact: v.impact,
        targets: v.nodes.map(node => node.target.join(' '))
    }))), AXE_TAGS);
    const report = violations
        .map(v => `  ${v.id} (${v.impact}): ${v.targets.join(', ')}`)
        .join('\n');
    assert.equal(violations.length, 0, `axe-core found violations in the ${state} state:\n${report}`);
}

/**
 * Exactly one h1, and no heading more than one level deeper than the one before it.
 * Hidden headings count too: they show up in later states.
 */
async function assertHeadingOutline(page) {
    const levels = await page.evaluate(() =>
        [...document.querySelectorAll('h1, h2, h3, h4, h5, h6')].map(h => Number(h.tagName[1])));
    assert.equal(levels.filter(level => level === 1).length, 1, `one h1 (outline: ${levels.join(' ')})`);
    assert.equal(levels[0], 1, `the h1 comes first (outline: ${levels.join(' ')})`);
    levels.forEach((level, i) => {
        if (i > 0) assert.ok(level <= levels[i - 1] + 1, `no level skipped downward (outline: ${levels.join(' ')})`);
    });
}

async function chooseFile(page, name, buffer, mimeType = DOCX_TYPE) {
    await page.locator('#fileInput').setInputFiles({ name, mimeType, buffer });
}

/** Convert a petition that has both conversion notes and checks for the UYAP editor */
async function convertWithNotesAndChecks(page) {
    await chooseFile(page, 'ekli-tablo-dilekcesi.docx', await petitions[2].build());
    await page.locator('#convertBtn:enabled').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    assert.ok(await page.locator('#conversionNotes').isVisible(), 'the notes are shown');
    assert.ok(await page.locator('#editorChecks').isVisible(), 'the checks for the UYAP editor are shown');
}

test('the page has one h1 and its heading levels never skip downward', async t => {
    const { page } = await openPage(t);
    await assertHeadingOutline(page);
    assert.equal(await page.locator('h1').textContent(), 'WORD TO UDF');
});

test('axe-core finds no WCAG 2.2 AA or best-practice violations on the initial page, in Turkish and English', async t => {
    const { page, cspViolations } = await openPage(t);
    assert.equal(await page.evaluate(() => document.documentElement.lang), 'tr');
    await assertNoViolations(page, 'initial Turkish');

    await page.locator('[data-set-lang="en"]').click();
    assert.equal(await page.evaluate(() => document.documentElement.lang), 'en');
    await assertNoViolations(page, 'initial English');
    assert.deepEqual(cspViolations, []);
});

test('axe-core finds no violations with a .docx chosen', async t => {
    const { page } = await openPage(t);
    await chooseFile(page, 'dilekce.docx', await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>'));
    await page.locator('#fileInfo').waitFor({ state: 'visible' });
    await assertNoViolations(page, 'file chosen');
});

test('axe-core finds no violations after a conversion with notes and checks for the UYAP editor', async t => {
    const { page } = await openPage(t);
    await convertWithNotesAndChecks(page);
    await assertNoViolations(page, 'converted');
    await assertHeadingOutline(page);
});

test('axe-core finds no violations when a file is refused', async t => {
    const { page } = await openPage(t);
    await chooseFile(page, 'eski.doc', Buffer.from('not a docx'), 'application/msword');
    await page.locator('#errorMessage').waitFor({ state: 'visible' });
    await assertNoViolations(page, 'refused file');
});

test('axe-core finds no violations on a 375px-wide screen after a conversion', async t => {
    const { page } = await openPage(t, { width: 375, height: 812 });
    await convertWithNotesAndChecks(page);
    await assertNoViolations(page, '375px converted');
});

test('axe-core finds no violations in the merge section: files listed, merged with a note, and refused, on wide and narrow screens', async t => {
    /** A .udf with its own header, so merging two leaves one out */
    const udf = async name => {
        const pool = `Büro ${name}\nMetin ${name}\n`;
        const header = `Büro ${name}`.length;
        const zip = new JSZip();
        zip.file('content.xml', `<template format_id="1.8"><content><![CDATA[${pool}]]></content><properties />` +
            `<elements resolver="hvl-default"><header><paragraph><content startOffset="0" length="${header}" /></paragraph></header>` +
            `<paragraph><content startOffset="${header + 1}" length="${`Metin ${name}`.length}" /></paragraph></elements><styles /></template>`);
        return { name: `${name}.udf`, mimeType: 'application/octet-stream', buffer: await zip.generateAsync({ type: 'nodebuffer' }) };
    };
    const files = [await udf('dava'), await udf('uzun-adli-bir-ek-dosyasi-'.repeat(4))];
    for (const viewport of [undefined, { width: 375, height: 812 }]) {
        const { page } = await openPage(t, viewport);
        const size = viewport ? 'narrow' : 'wide';
        await page.locator('#mergeInput').setInputFiles(files);
        await assertNoViolations(page, `${size}, files listed`);
        await page.locator('#mergeBtn').click();
        await page.locator('#mergeResult').waitFor({ state: 'visible' });
        assert.ok(await page.locator('#mergeNotes').isVisible(), 'the note is shown');
        await assertNoViolations(page, `${size}, merged`);
        await assertHeadingOutline(page);
        const overflow = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
        assert.equal(overflow, 0, `${size}: the page doesn't scroll sideways`);

        await page.locator('#mergeInput').setInputFiles({ name: 'dilekce.docx', mimeType: DOCX_TYPE, buffer: Buffer.from('x') });
        await page.locator('#mergeError').waitFor({ state: 'visible' });
        await assertNoViolations(page, `${size}, file refused`);
    }
});
