/**
 * Browser smoke test: serve the site from 127.0.0.1, open index.html in headless
 * Chromium and drive a whole conversion through the real page, its Content-Security-Policy,
 * the vendored JSZip and the browser's own DOMParser.
 *
 * Needs a Playwright Chromium (`bunx playwright install chromium`); run with `bun run test:browser`.
 */

const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { chromium } = require('playwright');
const { buildDocx, declareSize } = require('../helpers');
const { petitions } = require('../fixtures/petitions');
const { PdfPage, buildPdf } = require('../helpers/pdf');
const { startServer } = require('./server');

const { DOMParser } = new JSDOM('').window;
const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
// Long enough for a conversion on a slow CI machine, short enough that a broken step fails fast
const STEP_TIMEOUT = 15000;

let server;
let browser;
let origin;

before(async () => {
    server = await startServer();
    assert.equal(server.address().address, '127.0.0.1', 'the test server listens on loopback only');
    origin = `http://127.0.0.1:${server.address().port}`;
    browser = await chromium.launch();
});

// Runs even when a test fails, so no browser or server outlives the run
after(async () => {
    await browser?.close();
    if (server) await new Promise(resolve => server.close(resolve));
});

/**
 * Open the page in a fresh context, recording every console error, page error,
 * CSP violation, failed or off-origin request. The context closes when the test ends.
 * @param {import('node:test').TestContext} t
 * @param {string} [query] - e.g. '?lang=en'
 */
async function openPage(t, query = '') {
    const context = await browser.newContext({ acceptDownloads: true });
    t.after(() => context.close());
    const page = await context.newPage();
    page.setDefaultTimeout(STEP_TIMEOUT);

    const problems = { consoleErrors: [], pageErrors: [], cspViolations: [], failedRequests: [], foreignRequests: [] };
    page.on('console', message => {
        if (message.type() === 'error') problems.consoleErrors.push(message.text());
    });
    page.on('pageerror', error => problems.pageErrors.push(error.message));
    page.on('request', request => {
        // blob: URLs carry the origin that created them
        if (new URL(request.url()).origin !== origin) problems.foreignRequests.push(request.url());
    });
    page.on('requestfailed', request => problems.failedRequests.push(`${request.url()} ${request.failure()?.errorText}`));
    page.on('response', response => {
        if (response.status() >= 400) problems.failedRequests.push(`${response.url()} ${response.status()}`);
    });
    // Injected through the DevTools protocol, so the page's CSP doesn't block it
    await page.exposeFunction('reportCspViolation', violation => problems.cspViolations.push(violation));
    await page.addInitScript(() => {
        document.addEventListener('securitypolicyviolation', event => {
            window.reportCspViolation(`${event.violatedDirective} blocked ${event.blockedURI || 'inline'} ` +
                `(${event.sourceFile || ''}:${event.lineNumber})`);
        });
    });

    await page.goto(`${origin}/index.html${query}`, { waitUntil: 'load' });
    return { page, problems };
}

/**
 * Nothing went wrong on the page. `allowConsoleErrors` matches console errors a test expects.
 */
function assertClean(problems, { allowConsoleErrors = [] } = {}) {
    const consoleErrors = problems.consoleErrors
        .filter(text => !allowConsoleErrors.some(pattern => pattern.test(text)));
    assert.deepEqual({ ...problems, consoleErrors }, {
        consoleErrors: [], pageErrors: [], cspViolations: [], failedRequests: [], foreignRequests: []
    });
}

/** Choose a .docx through the file input, the way the browse dialog does */
async function chooseFile(page, name, buffer) {
    await page.locator('#fileInput').setInputFiles({ name, mimeType: DOCX_TYPE, buffer });
}

/** Choose a file, convert it and wait for the download section */
async function convertFile(page, name, buffer) {
    await chooseFile(page, name, buffer);
    await page.locator('#convertBtn:enabled').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
}

/** A small, valid .docx with no conversion findings */
const plainDocx = () => buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>');

test('the page loads with its scripts, styles and CSP, and nothing fails or leaves the origin', async t => {
    const { page, problems } = await openPage(t);

    // Every page script ran: the vendored JSZip, the converter classes and the app wiring
    assert.deepEqual(await page.evaluate(() => ({
        jszip: typeof JSZip,
        parser: typeof DocxParser,
        generator: typeof UdfGenerator,
        app: Boolean(window.app)
    })), { jszip: 'function', parser: 'function', generator: 'function', app: true });

    // The stylesheet applied: hidden sections are not displayed
    assert.equal(await page.locator('#downloadSection').evaluate(el => getComputedStyle(el).display), 'none');
    assert.equal(await page.locator('#convertBtn').isDisabled(), true);
    assertClean(problems);
});

test('a whole petition converts and downloads as a .udf holding its text', async t => {
    const { page, problems } = await openPage(t);
    const petition = petitions[0];

    await chooseFile(page, 'dava-dilekcesi.docx', await petition.build());
    assert.equal(await page.locator('#fileName').textContent(), 'dava-dilekcesi.docx');
    assert.equal(await page.locator('#fileInfo').isVisible(), true);
    assert.equal(await page.locator('#convertBtn').isEnabled(), true);

    await page.locator('#convertBtn').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    assert.equal(await page.locator('#errorMessage').isVisible(), false);

    // Keyboard and screen-reader users land on the result; the bar is a labelled progressbar at 100
    assert.equal(await page.evaluate(() => document.activeElement?.id), 'downloadBtn');
    const bar = page.getByRole('progressbar', { includeHidden: true });
    assert.equal(await bar.count(), 1);
    assert.equal(await bar.getAttribute('aria-valuenow'), '100');
    assert.equal(await bar.getAttribute('aria-label'), await page.evaluate(() => t('progress.label')));
    assert.equal(await page.locator('#progressText').getAttribute('role'), 'status');

    const [download] = await Promise.all([
        page.waitForEvent('download'),
        page.locator('#downloadBtn').click()
    ]);
    assert.equal(download.suggestedFilename(), 'dava-dilekcesi.udf');

    const udf = await JSZip.loadAsync(await fs.readFile(await download.path()));
    const xml = await udf.file('content.xml')?.async('string');
    assert.ok(xml, 'the .udf holds a content.xml');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    const content = doc.querySelector('template > content').textContent;
    for (const text of [...petition.texts, ...petition.footnotes]) {
        assert.ok(content.includes(text), `content.xml is missing ${JSON.stringify(text)}`);
    }
    for (const line of petition.checkBoxes) {
        assert.ok(content.includes(line), `content.xml is missing the check box line ${JSON.stringify(line)}`);
    }

    // The EKLER check boxes get the symbols note, one location line per box with its conversion
    // as an unquoted example, in both languages
    const symbolsNote = page.locator('#conversionNotesList li.conversion-note[data-code="symbols"]');
    assert.equal(await symbolsNote.count(), 1);
    const lines = symbolsNote.locator('.conversion-note-examples > li');
    const expectedLines = {
        tr: ['Paragraf 23 · “EKLER” başlığı altında · Wingdings F0FE → ☑', 'Paragraf 24 · “EKLER” başlığı altında · Wingdings F0FE → ☑',
            'Paragraf 25 · “EKLER” başlığı altında · Wingdings F0A8 → □'],
        en: ['Paragraph 23 · under “EKLER” · Wingdings F0FE → ☑', 'Paragraph 24 · under “EKLER” · Wingdings F0FE → ☑',
            'Paragraph 25 · under “EKLER” · Wingdings F0A8 → □']
    };
    assert.deepEqual(await lines.allTextContents(), expectedLines.tr);
    assert.equal(await page.locator('#conversionNotesHelp').isVisible(), true);
    for (const lang of ['en', 'tr']) {
        await page.locator(`[data-set-lang="${lang}"]`).click();
        assert.equal(await symbolsNote.locator('.conversion-note-text').textContent(),
            await page.evaluate(() => t('notes.symbols')), lang);
        assert.deepEqual(await lines.allTextContents(), expectedLines[lang], lang);
        assert.equal(await symbolsNote.locator('.conversion-note-examples-label').textContent(),
            await page.evaluate(() => t('notes.where')), lang);
    }
    assertClean(problems);
});

test('an unfilled content control is written as its placeholder text and shows one placeholderText note', async t => {
    const { page, problems } = await openPage(t);
    const placeholder = 'Metin girmek için buraya tıklayın.';
    const docx = await buildDocx('<w:p><w:r><w:t xml:space="preserve">Davacı: </w:t></w:r>' +
        `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:t>${placeholder}</w:t></w:r></w:sdtContent></w:sdt></w:p>`);
    await convertFile(page, 'yer-tutucu.docx', docx);
    await page.locator('#conversionNotes').waitFor({ state: 'visible' });
    const notes = page.locator('#conversionNotesList li.conversion-note');
    assert.equal(await notes.count(), 1);
    assert.equal(await notes.first().getAttribute('data-code'), 'placeholderText');
    const expectedLines = { tr: [`Paragraf 1 · “${placeholder}”`], en: [`Paragraph 1 · “${placeholder}”`] };
    for (const lang of ['en', 'tr']) {
        await page.locator(`[data-set-lang="${lang}"]`).click();
        assert.equal(await notes.first().locator('.conversion-note-text').textContent(),
            await page.evaluate(() => t('notes.placeholderText')), lang);
        assert.deepEqual(await notes.first().locator('.conversion-note-examples > li').allTextContents(), expectedLines[lang], lang);
    }

    const xml = await page.evaluate(async () =>
        (await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer())).file('content.xml').async('string'));
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.querySelector('template > content').textContent, `Davacı: ${placeholder}`);
    assertClean(problems);
});

test('the notes are ranked: a content note under its heading comes before a layout note and a formatting note, in TR and EN', async t => {
    const { page, problems } = await openPage(t);
    const REV = 'w:author="Avukat" w:date="2026-01-01T00:00:00Z"';
    // In the parser's order the line spacing comes first; the tracked change still leads
    const docx = await buildDocx(
        '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr><w:r><w:t>Tam satır</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>Çift çizgili</w:t></w:r></w:p>' +
        `<w:p><w:r><w:t xml:space="preserve">Metin </w:t></w:r><w:ins w:id="1" ${REV}><w:r><w:t>eklendi</w:t></w:r></w:ins></w:p>`);
    await convertFile(page, 'sirali.docx', docx);
    await page.locator('#conversionNotes').waitFor({ state: 'visible' });

    const codes = await page.locator('#conversionNotesList li.conversion-note').evaluateAll(items => items.map(item => item.dataset.code));
    assert.deepEqual(codes, ['trackedChanges', 'lineSpacing', 'underlineStyles']);
    const groups = page.locator('#conversionNotesList > .conversion-notes-tier');
    assert.deepEqual(await groups.evaluateAll(els => els.map(el => el.dataset.tier)), ['content', 'layout', 'formatting']);
    for (const lang of ['en', 'tr']) {
        await page.locator(`[data-set-lang="${lang}"]`).click();
        assert.deepEqual(await page.locator('.conversion-notes-tier-title').allTextContents(),
            await page.evaluate(l => ['notes.tierContent', 'notes.tierLayout', 'notes.tierFormatting'].map(key => I18N_STRINGS[l][key]), lang), lang);
    }
    // The content note is above the layout note on the page too
    const top = async code => (await page.locator(`li.conversion-note[data-code="${code}"]`).boundingBox()).y;
    assert.ok(await top('trackedChanges') < await top('lineSpacing'));
    assertClean(problems);
});

test('a text watermark is drawn on white, faded and turned, as the page\'s background', async t => {
    const { page, problems } = await openPage(t);
    const watermark = '<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" style="position:absolute;width:400pt;height:100pt;rotation:315;' +
        'mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" ' +
        'fillcolor="red" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:Arial" string="TASLAK"/></v:shape></w:pict></w:r></w:p>';
    await convertFile(page, 'filigran.docx', await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>', {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: watermark }]
    }));
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    const { corner, ink, darkest } = await page.evaluate(async () => {
        const xml = await (await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer())).file('content.xml').async('string');
        const data = new DOMParser().parseFromString(xml, 'application/xml').querySelector('bgImage').getAttribute('bgImageData');
        const bitmap = await createImageBitmap(new Blob([Uint8Array.from(atob(data), c => c.charCodeAt(0))], { type: 'image/png' }));
        const context = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d');
        context.drawImage(bitmap, 0, 0);
        const pixels = context.getImageData(0, 0, bitmap.width, bitmap.height).data;
        // In each quarter of the picture, how many pixels aren't white: text at 315 degrees runs from bottom left to top right
        const ink = [0, 0, 0, 0];
        let darkest = 255;
        for (let i = 0; i < pixels.length; i += 4) {
            const at = i / 4;
            darkest = Math.min(darkest, pixels[i + 1]);
            if (pixels[i + 1] < 200) ink[(at % bitmap.width >= bitmap.width / 2 ? 1 : 0) + (at / bitmap.width >= bitmap.height / 2 ? 2 : 0)]++;
        }
        return { corner: [...pixels.slice(0, 4)], ink, darkest };
    });
    assert.deepEqual(corner, [255, 255, 255, 255]);
    assert.ok(Math.abs(darkest - 128) <= 2, `half faded: ${darkest}`);
    assert.ok(ink[1] > 1000 && ink[2] > 1000 && ink[0] < ink[1] / 2 && ink[3] < ink[2] / 2, `quarters: ${ink}`);
    assert.equal(await page.locator('#conversionNotesList li.conversion-note').count(), 0);
    assertClean(problems);
});

test('a header is written into the .udf; a page number in the footer shows one conversion note; a file with no findings shows none', async t => {
    const { page, problems } = await openPage(t);

    const pageField = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const withHeader = await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>', {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>',
        parts: [
            { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
                inner: '<w:p><w:r><w:t>Ad Soyad Hukuk Bürosu</w:t></w:r></w:p>' },
            { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1',
                inner: `<w:p><w:r><w:t xml:space="preserve">Dosya No: 2026/0000 — Sayfa </w:t></w:r>${pageField}</w:p>` }
        ]
    });
    await convertFile(page, 'ust-bilgi.docx', withHeader);
    await page.locator('#conversionNotes').waitFor({ state: 'visible' });
    const notes = page.locator('#conversionNotesList li.conversion-note');
    assert.equal(await notes.count(), 1);
    assert.equal(await notes.first().getAttribute('data-code'), 'pageNumbers');
    assert.equal(await notes.first().locator('.conversion-note-text').textContent(),
        await page.evaluate(() => t('notes.pageNumbers')));

    // Converted by Chromium's own XML parser: header first, footer last, the field's result left out
    const xml = await page.evaluate(async () =>
        (await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer())).file('content.xml').async('string'));
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    assert.equal(doc.querySelector('template > content').textContent,
        'Ad Soyad Hukuk Bürosu' + 'Dilekçe metni' + 'Dosya No: 2026/0000 — Sayfa ' + '\u200B');
    assert.equal(doc.querySelector('elements > footer').getAttribute('pageNumber-spec'), 'BSP32_40');
    assert.deepEqual([...doc.querySelector('elements').children].map(el => el.localName), ['header', 'paragraph', 'footer']);

    await page.locator('#convertAnother').click();
    await convertFile(page, 'duz.docx', await plainDocx());
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);
    assert.equal(await page.locator('#conversionNotesList li.conversion-note').count(), 0);
    assertClean(problems);
});

test('a .docx with a malformed word/document.xml is refused as damaged', async t => {
    const { page, problems } = await openPage(t);

    // Truncated mid-run: the browser's DOMParser decides whether this is well-formed
    const zip = await JSZip.loadAsync(await plainDocx());
    zip.file('word/document.xml',
        `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body><w:p><w:r><w:t>Dilek`);
    await chooseFile(page, 'bozuk.docx', await zip.generateAsync({ type: 'nodebuffer' }));
    await page.locator('#convertBtn').click();

    await page.locator('#errorMessage').waitFor({ state: 'visible' });
    const expected = await page.evaluate(() => I18N_STRINGS.tr['error.corrupt']);
    assert.ok(expected, 'the dictionary has an error.corrupt message');
    assert.equal(await page.locator('#errorText').textContent(), expected);
    assert.equal(await page.locator('#downloadSection').isVisible(), false);
    assert.equal(await page.locator('#convertBtn').isVisible(), true);
    // app.js logs the underlying parse failure
    assertClean(problems, { allowConsoleErrors: [/^Conversion error:/, /^Error parsing DOCX:/] });
});

test('a .docx whose part declares more than the size limit is refused, and the next file converts', async t => {
    const { page, problems } = await openPage(t);

    // word/document.xml claims to decompress to 200 MiB, past the 100 MiB per-part limit
    const oversized = declareSize(await plainDocx(), 'word/document.xml', 200 * 1024 * 1024);
    await chooseFile(page, 'buyuk.docx', oversized);
    await page.locator('#convertBtn').click();

    await page.locator('#errorMessage').waitFor({ state: 'visible' });
    const expected = await page.evaluate(() => I18N_STRINGS.tr['error.tooLarge']);
    assert.ok(expected, 'the dictionary has an error.tooLarge message');
    assert.equal(await page.locator('#errorText').textContent(), expected);
    assert.equal(await page.locator('#downloadSection').isVisible(), false);

    await convertFile(page, 'dilekce.docx', await plainDocx());
    assert.equal(await page.locator('#errorMessage').isVisible(), false);
    assertClean(problems, { allowConsoleErrors: [/^Conversion error:/, /^Error parsing DOCX:/] });
});

test('the TR | EN toggle and ?lang=en switch the page to English', async t => {
    const { page, problems } = await openPage(t);
    const english = await page.evaluate(() => I18N_STRINGS.en['convert.button']);
    assert.equal(await page.evaluate(() => document.documentElement.lang), 'tr');
    assert.notEqual(await page.locator('#convertBtn').textContent(), english);

    await page.locator('[data-set-lang="en"]').click();
    assert.equal(await page.locator('#convertBtn').textContent(), english);
    assert.equal(await page.evaluate(() => document.documentElement.lang), 'en');
    assert.equal(await page.locator('[data-set-lang="en"]').getAttribute('aria-pressed'), 'true');
    assertClean(problems);

    const fresh = await openPage(t, '?lang=en');
    assert.equal(await fresh.page.evaluate(() => document.documentElement.lang), 'en');
    assert.equal(await fresh.page.locator('#convertBtn').textContent(), english);
    assertClean(fresh.problems);
});

test('"convert another" brings back the upload zone with no file selected', async t => {
    const { page, problems } = await openPage(t);
    await convertFile(page, 'dilekce.docx', await plainDocx());

    await page.locator('#convertAnother').click();
    await page.locator('#uploadZone').waitFor({ state: 'visible' });
    assert.equal(await page.locator('#downloadSection').isVisible(), false);
    assert.equal(await page.locator('#fileInfo').isVisible(), false);
    assert.equal(await page.locator('#convertBtn').isVisible(), true);
    assert.equal(await page.locator('#convertBtn').isDisabled(), true);
    assert.equal(await page.locator('#fileInput').evaluate(input => input.files.length), 0);
    assertClean(problems);
});

test('removing the file mid-conversion cancels it, and the next file converts under its own name', async t => {
    const { page, problems } = await openPage(t);

    // Hold the parser's result until the test releases it, so the file can be removed mid-way
    await page.evaluate(() => {
        window.heldParses = [];
        window.app.createParser = () => {
            const parser = new DocxParser();
            const parse = parser.parse.bind(parser);
            parser.parse = file => new Promise(resolve => window.heldParses.push(() => resolve(parse(file))));
            return parser;
        };
    });
    await chooseFile(page, 'a.docx', await buildDocx('<w:p><w:r><w:t>Dilekçe A</w:t></w:r></w:p>'));
    await page.locator('#convertBtn').click();
    await page.waitForFunction(() => window.heldParses.length === 1);
    assert.equal(await page.locator('#progressContainer').isVisible(), true);
    assert.equal(await page.locator('#progressText').textContent(), await page.evaluate(() => t('progress.parsing')));

    await page.locator('#removeFile').click();
    await page.locator('#uploadZone').waitFor({ state: 'visible' });
    assert.equal(await page.locator('#progressContainer').isVisible(), false);
    assert.equal(await page.locator('#convertBtn').isVisible(), true);
    assert.equal(await page.locator('#convertBtn').isDisabled(), true);

    await chooseFile(page, 'b.docx', await buildDocx('<w:p><w:r><w:t>Dilekçe B</w:t></w:r></w:p>'));
    await page.evaluate(() => window.heldParses[0]());
    // Give A's discarded result time to arrive: it must not show
    await page.evaluate(() => new Promise(resolve => setTimeout(resolve, 200)));
    assert.equal(await page.locator('#downloadSection').isVisible(), false);
    assert.equal(await page.locator('#fileName').textContent(), 'b.docx');

    await page.locator('#convertBtn').click();
    await page.waitForFunction(() => window.heldParses.length === 2);
    await page.evaluate(() => window.heldParses[1]());
    await page.locator('#downloadSection').waitFor({ state: 'visible' });

    const [download] = await Promise.all([
        page.waitForEvent('download'),
        page.locator('#downloadBtn').click()
    ]);
    assert.equal(download.suggestedFilename(), 'b.udf');
    const xml = await (await JSZip.loadAsync(await fs.readFile(await download.path()))).file('content.xml').async('string');
    assert.match(xml, /Dilekçe B/);
    assert.doesNotMatch(xml, /Dilekçe A/);
    assertClean(problems);
});

/**
 * Write a file to a temporary folder with a given last-modified time, so the browser reads
 * it from disk as it would a real revision. The folder is removed when the test ends.
 */
async function revisionOnDisk(t, name, buffer, modified) {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-to-udf-'));
    t.after(() => fs.rm(dir, { recursive: true, force: true }));
    const file = path.join(dir, name);
    await fs.writeFile(file, buffer);
    await fs.utimes(file, modified, modified);
    return file;
}

test('"replace source" with a same-name revision clears the old result and shows only the new one', async t => {
    const { page, problems } = await openPage(t);
    // Midday UTC, so both are 21 November in any time zone within ±11 hours
    const first = new Date(Date.UTC(2026, 10, 21, 12, 3, 9));
    const second = new Date(Date.UTC(2026, 10, 21, 12, 41, 37));
    const modifiedText = date => page.evaluate(ms => formatParam({ dateTime: ms }), date.getTime());

    const oldPath = await revisionOnDisk(t, 'dilekce.docx',
        await buildDocx('<w:p><w:r><w:t>Dilekçe eski sürüm</w:t></w:r></w:p><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>gizli</w:t></w:r></w:p>'), first);
    await page.locator('#fileInput').setInputFiles(oldPath);
    await page.locator('#convertBtn').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    await page.locator('#conversionNotes').waitFor({ state: 'visible' });
    const source = page.locator('#resultSourceFile');
    assert.ok((await source.textContent()).includes(await modifiedText(first)));
    assert.equal(await page.locator('#resultOutput').textContent(), 'İndirilecek: dilekce.udf');

    // Hold the next parse, so the page can be checked before the new result arrives
    await page.evaluate(() => {
        window.heldParses = [];
        const createParser = window.app.createParser.bind(window.app);
        window.app.createParser = () => {
            const parser = createParser();
            const parse = parser.parse.bind(parser);
            parser.parse = file => new Promise(resolve => window.heldParses.push(() => resolve(parse(file))));
            return parser;
        };
    });

    // The replace button opens a real file chooser; the keyboard reaches it
    const newPath = await revisionOnDisk(t, 'dilekce.docx',
        await buildDocx('<w:p><w:r><w:t>Dilekçe yeni sürüm</w:t></w:r></w:p>'), second);
    // Start waiting before the focus round trip: Playwright turns on chooser interception without
    // waiting for the browser, so an Enter that lands first opens an un-intercepted chooser
    const chooserShown = page.waitForEvent('filechooser');
    await page.locator('#replaceSource').focus();
    await page.keyboard.press('Enter');
    const chooser = await chooserShown;
    assert.equal(chooser.isMultiple(), false);
    await chooser.setFiles(newPath);

    await page.waitForFunction(() => window.heldParses.length === 1);
    assert.equal(await page.locator('#downloadSection').isVisible(), false);
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);
    assert.equal(await source.textContent(), '');
    assert.equal(await page.evaluate(() => window.app.convertedBlob), null);
    assert.equal(await page.locator('#progressContainer').isVisible(), true);

    await page.evaluate(() => window.heldParses[0]());
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    assert.equal(await page.evaluate(() => document.activeElement?.id), 'downloadBtn');
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);
    const shown = await source.textContent();
    assert.ok(shown.includes(await modifiedText(second)), shown);
    assert.ok(!shown.includes(await modifiedText(first)), shown);

    const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#downloadBtn').click()]);
    assert.equal(download.suggestedFilename(), 'dilekce.udf');
    const xml = await (await JSZip.loadAsync(await fs.readFile(await download.path()))).file('content.xml').async('string');
    assert.match(xml, /Dilekçe yeni sürüm/);
    assert.doesNotMatch(xml, /eski sürüm/);

    // EN writes the lines again, times included
    await page.locator('[data-set-lang="en"]').click();
    assert.match(await source.textContent(), /^Source: dilekce\.docx \(.+, modified 11\/21\/2026, /);
    assert.equal(await page.locator('#replaceSource').textContent(), 'REPLACE SOURCE');
    assertClean(problems);
});

test('on a 390px-wide screen a long source line wraps without scrolling the page sideways', async t => {
    const { page, problems } = await openPage(t);
    await page.setViewportSize({ width: 390, height: 844 });
    const name = 'Asliye-Hukuk-Mahkemesi-Dava-Dilekcesi-Davaci-Vekili-Son-Hali-Revize-3.docx';
    await convertFile(page, name, await plainDocx());
    assert.ok((await page.locator('#resultSourceFile').textContent()).includes(name));
    assert.deepEqual(await page.evaluate(() => ({
        scroll: document.documentElement.scrollWidth,
        width: document.documentElement.clientWidth
    })).then(({ scroll, width }) => scroll <= width), true, 'no horizontal scroll');
    const box = await page.locator('#resultSource').boundingBox();
    assert.ok(box.x >= 0 && box.x + box.width <= 390, `source block fits: ${JSON.stringify(box)}`);
    for (const id of ['replaceSource', 'convertAnother']) {
        const button = await page.locator(`#${id}`).boundingBox();
        assert.ok(button.x >= 0 && button.x + button.width <= 390, `${id} fits`);
    }
    assertClean(problems);
});

/**
 * Press Tab until `id` has focus, checking after every press that focus is on a real control,
 * never <body>. Returns the ids passed on the way.
 */
async function tabTo(page, id, maxPresses = 40) {
    const passed = [];
    for (let i = 0; i < maxPresses; i++) {
        await page.keyboard.press('Tab');
        const focused = await page.evaluate(() => {
            const el = document.activeElement;
            return { body: !el || el === document.body, id: el?.id || el?.localName };
        });
        assert.equal(focused.body, false, `Tab ${i + 1} left focus on <body> (after ${passed.join(', ')})`);
        passed.push(focused.id);
        if (focused.id === id) return passed;
    }
    assert.fail(`Tab never reached #${id}: ${passed.join(', ')}`);
}

const activeId = page => page.evaluate(() =>
    (document.activeElement === document.body ? '<body>' : document.activeElement?.id || document.activeElement?.localName));

test('the loop works by keyboard alone: focus follows each step and the result is announced', async t => {
    const { page, problems } = await openPage(t);

    // Banner links sit on the black banner, so their keyboard focus outline must be white
    for (const selector of ['.wordmark', '.sticker-tab']) {
        await page.keyboard.press('Tab');
        const focus = await page.evaluate(sel => {
            const el = document.activeElement;
            const style = el ? getComputedStyle(el) : null;
            return {
                matches: Boolean(el && el.matches(sel)),
                outlineStyle: style?.outlineStyle,
                outlineColor: style?.outlineColor
            };
        }, selector);
        assert.deepEqual(focus, { matches: true, outlineStyle: 'dotted', outlineColor: 'rgb(255, 255, 255)' }, selector);
    }

    // From the banner to the file input; the upload zone shows the dotted focus ring
    await tabTo(page, 'fileInput');
    assert.equal(await page.locator('#uploadZone').evaluate(el => getComputedStyle(el).outlineStyle), 'dotted');

    // The native dialog can't be driven, so the file is set on the focused input
    await chooseFile(page, 'dilekce.docx', await plainDocx());
    assert.equal(await activeId(page), 'convertBtn');
    assert.equal(await page.locator('#uploadZone').isVisible(), false);

    // Record the result status's text when the result is revealed, and every text it holds after
    await page.evaluate(() => {
        const section = document.getElementById('downloadSection');
        const status = document.getElementById('resultStatus');
        window.__statusAtReveal = null;
        window.__statusTexts = [];
        new MutationObserver(() => {
            if (!section.classList.contains('hidden') && window.__statusAtReveal === null) window.__statusAtReveal = status.textContent;
        }).observe(section, { attributes: true, attributeFilter: ['class'] });
        new MutationObserver(() => window.__statusTexts.push(status.textContent))
            .observe(status, { childList: true, characterData: true, subtree: true });
    });
    await page.keyboard.press('Enter');
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    const complete = await page.evaluate(() => t('result.announce'));
    await page.waitForFunction(text => document.getElementById('resultStatus').textContent === text, complete);
    assert.equal(await activeId(page), 'downloadBtn');
    assert.equal(await page.evaluate(() => window.__statusAtReveal), '', 'revealed empty');
    assert.deepEqual(await page.evaluate(() => window.__statusTexts), [complete], 'filled once');
    assert.equal(await page.locator('#resultStatus').getAttribute('role'), 'status');

    // Tab reaches KAYNAĞI DEĞİŞTİR, then "convert another"
    await tabTo(page, 'replaceSource', 3);
    await tabTo(page, 'convertAnother', 1);
    await page.keyboard.press('Enter');
    await page.locator('#uploadZone').waitFor({ state: 'visible' });
    assert.equal(await activeId(page), 'fileInput');
    assert.equal(await page.locator('#resultStatus').textContent(), '');
    assertClean(problems);
});

test('with notes, the announcement counts them in TR and EN, and the notes are a labelled region', async t => {
    const { page, problems } = await openPage(t);
    await chooseFile(page, 'dava-dilekcesi.docx', await petitions[0].build());
    await page.keyboard.press('Enter');
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    assert.equal(await activeId(page), 'downloadBtn');

    const count = await page.locator('#conversionNotesList li.conversion-note').count();
    assert.ok(count >= 1, 'the petition has conversion notes');
    const expected = await page.evaluate(n => (n === 1 ? t('result.announceOneNote') : t('result.announceNotes', { count: n })), count);
    assert.match(expected, new RegExp(`^Dönüştürme tamamlandı\\. Bu dönüşümle ilgili ${count} not var\\.$`));
    await page.waitForFunction(text => document.getElementById('resultStatus').textContent === text, expected);

    await page.locator('[data-set-lang="en"]').click();
    assert.equal(await page.locator('#resultStatus').textContent(),
        count === 1 ? 'Conversion complete. 1 note on this conversion.' : `Conversion complete. ${count} notes on this conversion.`);

    const region = page.getByRole('region', { name: await page.evaluate(() => t('notes.title')) });
    assert.equal(await region.count(), 1);
    assert.equal(await region.getAttribute('id'), 'conversionNotes');
    assertClean(problems);
});

test('a picture cropped in Word is embedded as only its visible part, PNG as PNG and JPEG as JPEG, with no note', async t => {
    const { page, problems } = await openPage(t);

    // A 200x100 picture, red on the left half and blue on the right, encoded by the page's own canvas
    const source = async type => Buffer.from(await page.evaluate(async mime => {
        const canvas = new OffscreenCanvas(200, 100);
        const context = canvas.getContext('2d');
        context.fillStyle = '#ff0000';
        context.fillRect(0, 0, 100, 100);
        context.fillStyle = '#0000ff';
        context.fillRect(100, 0, 100, 100);
        const blob = await canvas.convertToBlob({ type: mime, quality: 1 });
        return [...new Uint8Array(await blob.arrayBuffer())];
    }, type));
    const png = await source('image/png');
    const jpeg = await source('image/jpeg');

    const picture = rId => '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/><a:srcRect r="50000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const docx = await buildDocx(`<w:p><w:r><w:t>Ek-1</w:t></w:r>${picture('rId_left')}</w:p>` +
        `<w:p><w:r><w:t>Ek-2</w:t></w:r>${picture('rId_scan')}</w:p>`,
    { media: { 'left.png': png, 'scan.jpg': jpeg } });
    await convertFile(page, 'kirpilmis.docx', docx);
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);

    // Decode each embedded picture in the page and count its pixels by colour
    const pictures = await page.evaluate(async () => {
        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        const xml = await udf.file('content.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml');
        return Promise.all([...doc.querySelectorAll('image')].map(async image => {
            const bytes = Uint8Array.from(atob(image.getAttribute('imageData')), c => c.charCodeAt(0));
            const bitmap = await createImageBitmap(new Blob([bytes]));
            const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
            const context = canvas.getContext('2d');
            context.drawImage(bitmap, 0, 0);
            const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
            let red = 0;
            let blue = 0;
            for (let i = 0; i < data.length; i += 4) {
                if (data[i] > 200 && data[i + 2] < 60) red++;
                if (data[i + 2] > data[i]) blue++;
            }
            return {
                format: bytes[0] === 0x89 ? 'png' : bytes[0] === 0xFF ? 'jpeg' : 'other',
                width: bitmap.width, height: bitmap.height,
                shown: [image.getAttribute('width'), image.getAttribute('height')],
                red, blue
            };
        }));
    });
    assert.deepEqual(pictures.map(({ format, width, height, shown, blue }) => ({ format, width, height, shown, blue })), [
        { format: 'png', width: 100, height: 100, shown: ['75', '75'], blue: 0 },
        { format: 'jpeg', width: 100, height: 100, shown: ['75', '75'], blue: 0 }
    ]);
    assert.equal(pictures[0].red, 100 * 100, 'every pixel of the cropped PNG is red');
    assert.ok(pictures[1].red > 100 * 100 * 0.9, 'the cropped JPEG is red');
    assertClean(problems);
});

test('crops padding outward, turns by any angle and photos with an EXIF orientation are drawn as in Word', async t => {
    const { page, problems } = await openPage(t);

    // A 200x100 pixel picture red on its left half and blue on its right, encoded by the page's own canvas
    const source = async type => Buffer.from(await page.evaluate(async mime => {
        const canvas = new OffscreenCanvas(200, 100);
        const context = canvas.getContext('2d');
        context.fillStyle = '#ff0000';
        context.fillRect(0, 0, 100, 100);
        context.fillStyle = '#0000ff';
        context.fillRect(100, 0, 100, 100);
        const blob = await canvas.convertToBlob({ type: mime, quality: 1 });
        return [...new Uint8Array(await blob.arrayBuffer())];
    }, type));
    const png = await source('image/png');
    const jpeg = await source('image/jpeg');
    // The JPEG with an EXIF orientation of 6 (turn a quarter right to show), which Word ignores
    const exif = Buffer.from([0xFF, 0xE1, 0, 34, 0x45, 0x78, 0x69, 0x66, 0, 0, 0x4D, 0x4D, 0, 42, 0, 0, 0, 8, 0, 1,
        1, 0x12, 0, 3, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]);
    const photo = Buffer.concat([jpeg.subarray(0, 2), exif, jpeg.subarray(2)]);

    const picture = (rId, { srcRect = '', xfrm = '' }) => '<w:p><w:r><w:t>Ek</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm${xfrm}><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm></pic:spPr></pic:pic>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const docx = await buildDocx(
        picture('rId_logo', { srcRect: '<a:srcRect l="-50000" r="50000"/>' }) +
        picture('rId_scan', { srcRect: '<a:srcRect l="-50000" r="50000"/>' }) +
        picture('rId_logo', { xfrm: ' rot="2700000"' }) +
        picture('rId_scan', { xfrm: ' rot="2700000"' }) +
        picture('rId_photo', { srcRect: '<a:srcRect r="50000"/>' }),
        { media: { 'logo.png': png, 'scan.jpg': jpeg, 'photo.jpg': photo } });
    await convertFile(page, 'resimler.docx', docx);
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);

    // Each embedded picture's size, and its colour at the centre of its left and right quarters and in its corner
    const pictures = await page.evaluate(async () => {
        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        const doc = new DOMParser().parseFromString(await udf.file('content.xml').async('string'), 'application/xml');
        return Promise.all([...doc.querySelectorAll('image')].map(async image => {
            const bytes = Uint8Array.from(atob(image.getAttribute('imageData')), c => c.charCodeAt(0));
            const bitmap = await createImageBitmap(new Blob([bytes]));
            const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
            const context = canvas.getContext('2d');
            context.drawImage(bitmap, 0, 0);
            const colour = (x, y) => {
                const [r, g, b, a] = context.getImageData(Math.floor(x * bitmap.width), Math.floor(y * bitmap.height), 1, 1).data;
                if (a === 0) return 'clear';
                if (r > 200 && g > 200 && b > 200) return 'white';
                return r > 200 && b < 60 ? 'red' : b > 200 && r < 60 ? 'blue' : 'other';
            };
            return [image.getAttribute('width'), image.getAttribute('height'), bitmap.width, bitmap.height,
                colour(0.25, 0.5), colour(0.75, 0.5), colour(0.02, 0.02)];
        }));
    });
    // A picture turned by 45 degrees: 150 by 75 points reach 159 by 159, its red end up and to the left
    assert.deepEqual(pictures, [
        ['150', '75', 200, 100, 'clear', 'red', 'clear'],
        ['150', '75', 200, 100, 'white', 'red', 'white'],
        ['159', '159', 212, 212, 'red', 'blue', 'clear'],
        ['159', '159', 212, 212, 'red', 'blue', 'white'],
        ['150', '75', 100, 100, 'red', 'red', 'red']
    ]);
    assertClean(problems);
});

test('a picture turned or mirrored in Word is embedded turned: the flip first, then the turn, with no note', async t => {
    const { page, problems } = await openPage(t);

    // A picture red on its left half and blue on its right, encoded by the page's own canvas
    const source = async (type, width, height) => Buffer.from(await page.evaluate(async ([mime, w, h]) => {
        const canvas = new OffscreenCanvas(w, h);
        const context = canvas.getContext('2d');
        context.fillStyle = '#ff0000';
        context.fillRect(0, 0, w / 2, h);
        context.fillStyle = '#0000ff';
        context.fillRect(w / 2, 0, w / 2, h);
        const blob = await canvas.convertToBlob({ type: mime, quality: 1 });
        return [...new Uint8Array(await blob.arrayBuffer())];
    }, [type, width, height]));
    const png = await source('image/png', 2, 1);
    const jpeg = await source('image/jpeg', 40, 20);

    // A 150x75 pt picture with its pic:spPr a:xfrm
    const picture = (rId, attributes) => '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm ${attributes}><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm></pic:spPr></pic:pic>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const docx = await buildDocx(`<w:p><w:r><w:t>Ek-1</w:t></w:r>${picture('rId_scan', 'rot="5400000"')}</w:p>` +
        `<w:p><w:r><w:t>Ek-2</w:t></w:r>${picture('rId_scan', 'rot="5400000" flipH="1"')}</w:p>` +
        `<w:p><w:r><w:t>Ek-3</w:t></w:r>${picture('rId_photo', 'flipH="1"')}</w:p>`,
    { media: { 'scan.png': png, 'photo.jpg': jpeg } });
    await convertFile(page, 'dondurulmus.docx', docx);
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);

    // Decode each embedded picture in the page and name the colour of its two halves: top and
    // bottom of a 1x2 picture, left and right of a wider one
    const pictures = await page.evaluate(async () => {
        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        const xml = await udf.file('content.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml');
        return Promise.all([...doc.querySelectorAll('image')].map(async image => {
            const bytes = Uint8Array.from(atob(image.getAttribute('imageData')), c => c.charCodeAt(0));
            const bitmap = await createImageBitmap(new Blob([bytes]));
            const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
            const context = canvas.getContext('2d');
            context.drawImage(bitmap, 0, 0);
            const colour = (x, y) => {
                const [r, , b] = context.getImageData(x, y, 1, 1).data;
                return r > 200 && b < 60 ? 'red' : b > 200 && r < 60 ? 'blue' : 'other';
            };
            const sample = bitmap.width === 1
                ? [colour(0, 0), colour(0, 1)]
                : [colour(Math.floor(bitmap.width / 4), Math.floor(bitmap.height / 2)),
                    colour(Math.floor(bitmap.width * 3 / 4), Math.floor(bitmap.height / 2))];
            return {
                format: bytes[0] === 0x89 ? 'png' : bytes[0] === 0xFF ? 'jpeg' : 'other',
                width: bitmap.width, height: bitmap.height,
                shown: [image.getAttribute('width'), image.getAttribute('height')],
                sample
            };
        }));
    });
    assert.deepEqual(pictures, [
        // Turned 90 degrees clockwise: the left half on top
        { format: 'png', width: 1, height: 2, shown: ['75', '150'], sample: ['red', 'blue'] },
        // Mirrored first, then turned: the right half on top
        { format: 'png', width: 1, height: 2, shown: ['75', '150'], sample: ['blue', 'red'] },
        // Mirrored: the right half on the left
        { format: 'jpeg', width: 40, height: 20, shown: ['150', '75'], sample: ['blue', 'red'] }
    ]);
    assertClean(problems);
});

test('a picture set to Grayscale or Black and White in Word is embedded gray or black and white, in its own format, with no note', async t => {
    const { page, problems } = await openPage(t);

    // A 40x20 picture in four 10x20 bands: red, green, blue, then white at half opacity (a JPEG
    // has no alpha, so its last band is that white over black: mid gray), encoded by the page's
    // own canvas
    const source = async type => Buffer.from(await page.evaluate(async mime => {
        const canvas = new OffscreenCanvas(40, 20);
        const context = canvas.getContext('2d');
        ['#ff0000', '#00ff00', '#0000ff', 'rgba(255, 255, 255, 0.5)'].forEach((colour, band) => {
            context.fillStyle = colour;
            context.fillRect(band * 10, 0, 10, 20);
        });
        const blob = await canvas.convertToBlob({ type: mime, quality: 1 });
        return [...new Uint8Array(await blob.arrayBuffer())];
    }, type));
    const png = await source('image/png');
    const jpeg = await source('image/jpeg');

    const picture = (rId, blip) => '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const vml = rId => `<w:r><w:pict><v:shape type="#_x0000_t75" style="width:150pt;height:75pt"><v:imagedata r:id="${rId}" grayscale="t"/></v:shape></w:pict></w:r>`;
    const docx = await buildDocx([
        picture('rId_logo', '<a:grayscl/>'),
        picture('rId_scan', '<a:grayscl/>'),
        picture('rId_logo', '<a:biLevel thresh="50000"/>'),
        picture('rId_logo', '<a:biLevel thresh="20000"/>'),
        vml('rId_logo')
    ].map((run, i) => `<w:p><w:r><w:t>Ek-${i + 1}</w:t></w:r>${run}</w:p>`).join(''),
    { media: { 'logo.png': png, 'scan.jpg': jpeg } });
    await convertFile(page, 'gri.docx', docx);
    assert.equal(await page.locator('#conversionNotes').isVisible(), false);

    // Decode each embedded picture in the page: the middle pixel of each band, and whether every
    // pixel is black or white
    const pictures = await page.evaluate(async () => {
        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        const xml = await udf.file('content.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml');
        return Promise.all([...doc.querySelectorAll('image')].map(async image => {
            const bytes = Uint8Array.from(atob(image.getAttribute('imageData')), c => c.charCodeAt(0));
            const bitmap = await createImageBitmap(new Blob([bytes]), { premultiplyAlpha: 'none' });
            const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
            const context = canvas.getContext('2d');
            context.drawImage(bitmap, 0, 0);
            const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
            const pixel = (x, y) => Array.from(data.slice((y * bitmap.width + x) * 4, (y * bitmap.width + x) * 4 + 4));
            let blackOrWhite = true;
            for (let i = 0; i < data.length; i += 4) {
                if (![0, 255].includes(data[i]) || data[i + 1] !== data[i] || data[i + 2] !== data[i]) blackOrWhite = false;
            }
            return {
                format: bytes[0] === 0x89 ? 'png' : bytes[0] === 0xFF ? 'jpeg' : 'other',
                width: bitmap.width, height: bitmap.height,
                shown: [image.getAttribute('width'), image.getAttribute('height')],
                bands: [5, 15, 25, 35].map(x => pixel(x, 10)),
                blackOrWhite
            };
        }));
    });
    assert.deepEqual(pictures.map(({ format, width, height, shown }) => ({ format, width, height, shown })), [
        { format: 'png', width: 40, height: 20, shown: ['150', '75'] },
        { format: 'jpeg', width: 40, height: 20, shown: ['150', '75'] },
        { format: 'png', width: 40, height: 20, shown: ['150', '75'] },
        { format: 'png', width: 40, height: 20, shown: ['150', '75'] },
        { format: 'png', width: 40, height: 20, shown: ['150', '75'] }
    ]);
    const near = (actual, expected, tolerance, message) =>
        assert.ok(Math.abs(actual - expected) <= tolerance, `${message}: ${actual} is not ${expected} ± ${tolerance}`);
    // The BT.601 luma of red, green, blue and white (mid gray in the JPEG)
    for (const index of [0, 1, 4]) {
        const jpeg = pictures[index].format === 'jpeg';
        const lumas = [76, 150, 29, jpeg ? 128 : 255];
        const tolerance = jpeg ? 4 : 1;
        pictures[index].bands.forEach(([r, g, b], band) => {
            near(g, r, tolerance, `picture ${index + 1}, band ${band + 1} is gray (G = R)`);
            near(b, r, tolerance, `picture ${index + 1}, band ${band + 1} is gray (B = R)`);
            near(r, lumas[band], tolerance + 1, `picture ${index + 1}, band ${band + 1} has its luma`);
        });
    }
    // The PNG's alpha is kept
    near(pictures[0].bands[3][3], 128, 2, 'the grayed PNG keeps its half-transparent band');
    near(pictures[4].bands[3][3], 128, 2, 'the VML grayed PNG keeps its half-transparent band');

    // Black and White at 50%: red and blue are below half the luminance, green and white aren't;
    // at 20% only blue is
    assert.equal(pictures[2].blackOrWhite, true, 'Black and White at 50% leaves only black and white pixels');
    assert.equal(pictures[3].blackOrWhite, true, 'Black and White at 20% leaves only black and white pixels');
    assert.deepEqual(pictures[2].bands.map(([r]) => r), [0, 255, 0, 255]);
    assert.deepEqual(pictures[3].bands.map(([r]) => r), [255, 255, 0, 255]);
    near(pictures[2].bands[3][3], 128, 2, 'Black and White keeps the PNG\'s alpha');
    assertClean(problems);
});

/**
 * A 4x2 GIF89a with a 4-colour palette (red, blue, unused, black) whose index 2 is transparent:
 * red over blue on the left half, transparent on the right. A second frame, all black, follows,
 * as in an animated GIF; Word prints the first.
 */
function transparentGif() {
    const frame = indices => {
        // LZW with 2-bit pixels (3-bit codes): a clear code before every two pixels keeps the
        // code width at 3 bits
        const codes = [];
        for (let i = 0; i < indices.length; i += 2) codes.push(4, ...indices.slice(i, i + 2));
        codes.push(5);
        const bytes = [];
        let bits = 0;
        let count = 0;
        for (const code of codes) {
            bits |= code << count;
            count += 3;
            while (count >= 8) {
                bytes.push(bits & 0xFF);
                bits >>= 8;
                count -= 8;
            }
        }
        if (count > 0) bytes.push(bits & 0xFF);
        return [
            // Graphic control extension: transparent colour index 2, keep the previous frame
            0x21, 0xF9, 0x04, 0x05, 0x0A, 0x00, 0x02, 0x00,
            // Image descriptor: 4x2 at 0,0, no local palette
            0x2C, 0x00, 0x00, 0x00, 0x00, 0x04, 0x00, 0x02, 0x00, 0x00,
            0x02, bytes.length, ...bytes, 0x00
        ];
    };
    return Buffer.from([
        ...Buffer.from('GIF89a', 'latin1'), 0x04, 0x00, 0x02, 0x00, 0x91, 0x00, 0x00,
        0xFF, 0x00, 0x00, 0x00, 0x00, 0xFF, 0x00, 0xFF, 0x00, 0x00, 0x00, 0x00,
        ...frame([0, 0, 2, 2, 1, 1, 2, 2]),
        ...frame([3, 3, 3, 3, 3, 3, 3, 3]),
        0x3B
    ]);
}

/** A 3x2 24-bit BMP: red, green, blue on top, then white, black, white */
function rgbBmp() {
    const rowSize = 12; // 3 pixels of 3 bytes, padded to 4
    const header = Buffer.alloc(54);
    header.write('BM', 0, 'latin1');
    header.writeUInt32LE(54 + rowSize * 2, 2);
    header.writeUInt32LE(54, 10);
    header.writeUInt32LE(40, 14);
    header.writeInt32LE(3, 18);
    header.writeInt32LE(2, 22);
    header.writeUInt16LE(1, 26);
    header.writeUInt16LE(24, 28);
    // Rows bottom up, pixels in BGR order
    const row = pixels => Buffer.concat([Buffer.from(pixels.flatMap(([r, g, b]) => [b, g, r])), Buffer.alloc(3)]);
    return Buffer.concat([header,
        row([[255, 255, 255], [0, 0, 0], [255, 255, 255]]),
        row([[255, 0, 0], [0, 255, 0], [0, 0, 255]])]);
}

test('a GIF, BMP and WebP picture, in the body, the header and a footnote, is embedded as PNG with its size and transparency, with no unsupportedImage note', async t => {
    const { page, problems } = await openPage(t);

    // A 6x4 WebP, red on its left half and transparent on its right, encoded by the page's own canvas
    const webp = Buffer.from(await page.evaluate(async () => {
        const canvas = new OffscreenCanvas(6, 4);
        const context = canvas.getContext('2d');
        context.fillStyle = '#ff0000';
        context.fillRect(0, 0, 3, 4);
        const blob = await canvas.convertToBlob({ type: 'image/webp', quality: 1 });
        return [...new Uint8Array(await blob.arrayBuffer())];
    }));
    assert.equal(webp.toString('latin1', 8, 12), 'WEBP', 'the page encodes WebP');
    const gif = transparentGif();
    const bmp = rgbBmp();

    const picture = rId => '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const docx = await buildDocx(
        `<w:p><w:r><w:t>Baro logosu</w:t></w:r>${picture('rId_logo')}</w:p>` +
        `<w:p><w:r><w:t>Kaşe</w:t></w:r>${picture('rId_stamp')}</w:p>` +
        `<w:p><w:r><w:t>İmza</w:t></w:r>${picture('rId_sign')}</w:p>` +
        '<w:p><w:r><w:t>Dipnotlu</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>', {
            media: { 'logo.gif': gif, 'stamp.bmp': bmp, 'sign.webp': webp },
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
                inner: `<w:p><w:r><w:t>Hukuk Bürosu</w:t></w:r>${picture('rIdLogo')}</w:p>`, rels: { rIdLogo: 'media/logo.gif' } }],
            footnotes: { 1: `<w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Ek</w:t></w:r>${picture('rIdNoteLogo')}</w:p>` },
            footnoteRels: { rIdNoteLogo: 'media/logo.gif' }
        });
    await convertFile(page, 'logolu.docx', docx);
    assert.equal(await page.locator('#conversionNotesList li.conversion-note[data-code="unsupportedImage"]').count(), 0);

    // Decode each embedded picture in the page: its format, size and every pixel's RGBA
    const pictures = await page.evaluate(async () => {
        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        const xml = await udf.file('content.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml');
        return Promise.all([...doc.querySelectorAll('image')].map(async image => {
            const bytes = Uint8Array.from(atob(image.getAttribute('imageData')), c => c.charCodeAt(0));
            const bitmap = await createImageBitmap(new Blob([bytes]), { premultiplyAlpha: 'none' });
            const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
            const context = canvas.getContext('2d');
            context.drawImage(bitmap, 0, 0);
            const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
            const pixels = [];
            for (let i = 0; i < data.length; i += 4) pixels.push(Array.from(data.slice(i, i + 4)));
            return {
                png: [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A].every((byte, i) => bytes[i] === byte),
                in: image.closest('header') ? 'header' : 'body',
                width: bitmap.width, height: bitmap.height,
                pixels
            };
        }));
    });
    assert.deepEqual(pictures.map(({ png, width, height, ...rest }) => ({ png, in: rest.in, width, height })), [
        { png: true, in: 'header', width: 4, height: 2 },
        { png: true, in: 'body', width: 4, height: 2 },
        { png: true, in: 'body', width: 3, height: 2 },
        { png: true, in: 'body', width: 6, height: 4 },
        { png: true, in: 'body', width: 4, height: 2 }
    ]);
    const RED = [255, 0, 0, 255];
    const BLUE = [0, 0, 255, 255];
    const CLEAR = [0, 0, 0, 0];
    // The GIF's first frame, its transparent pixels kept transparent, in the header, body and footnote
    for (const index of [0, 1, 4]) {
        assert.deepEqual(pictures[index].pixels.map(([r, g, b, a]) => a === 0 ? CLEAR : [r, g, b, a]),
            [RED, RED, CLEAR, CLEAR, BLUE, BLUE, CLEAR, CLEAR], `GIF picture ${index + 1}`);
    }
    assert.deepEqual(pictures[2].pixels, [RED, [0, 255, 0, 255], BLUE, [255, 255, 255, 255], [0, 0, 0, 255], [255, 255, 255, 255]]);
    const sign = pictures[3].pixels;
    assert.ok(sign.every((pixel, i) => (i % 6 < 3 ? pixel[0] > 240 && pixel[3] === 255 : pixel[3] === 0)),
        'the WebP keeps its red half opaque and its other half transparent');
    assertClean(problems);
});

test('the notes save as a .txt receipt with the source\'s and the .udf\'s SHA-256, and print as only the result', async t => {
    const { page, problems } = await openPage(t);
    const { createHash } = require('node:crypto');
    const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
    const docx = await buildDocx('<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr><w:r><w:t>Tam satır</w:t></w:r></w:p>');
    await convertFile(page, 'Dilekçe Taslağı.docx', docx);

    const [udfDownload] = await Promise.all([page.waitForEvent('download'), page.locator('#downloadBtn').click()]);
    const udfBytes = await fs.readFile(await udfDownload.path());

    // The buttons follow the download button in the tab order
    await page.locator('#downloadBtn').focus();
    await page.keyboard.press('Tab');
    assert.equal(await page.evaluate(() => document.activeElement?.id), 'saveNotesBtn');
    await page.keyboard.press('Tab');
    assert.equal(await page.evaluate(() => document.activeElement?.id), 'printNotesBtn');

    const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#saveNotesBtn').click()]);
    assert.equal(download.suggestedFilename(), 'Dilekçe Taslağı-donusum-notlari.txt');
    const bytes = await fs.readFile(await download.path());
    assert.deepEqual([...bytes.subarray(0, 3)], [0xef, 0xbb, 0xbf]);
    const lines = bytes.toString('utf8').slice(1).split('\r\n');
    const strings = await page.evaluate(() => I18N_STRINGS.tr);
    assert.equal(lines[1], strings['receipt.notVerified']);
    assert.equal(lines[4], `Kaynak SHA-256: ${sha256(docx)}`);
    assert.equal(lines[6], `UDF SHA-256: ${sha256(udfBytes)}`);
    assert.equal(lines.find(line => line.startsWith('* ')), `* ${strings['notes.lineSpacing']}`);
    assert.ok(lines.includes('  - Paragraf 1 · “Tam satır”'));

    // English after converting: an English receipt under an English name
    await page.locator('[data-set-lang="en"]').click();
    const [english] = await Promise.all([page.waitForEvent('download'), page.locator('#saveNotesBtn').click()]);
    assert.equal(english.suggestedFilename(), 'Dilekçe Taslağı-conversion-notes.txt');
    const englishLines = (await fs.readFile(await english.path(), 'utf8')).slice(1).split('\r\n');
    assert.match(englishLines[1], /not been checked in the UYAP Document Editor/);
    await page.locator('[data-set-lang="tr"]').click();

    // On paper: the heading, the not-checked line, the source lines and the notes, and none of the page's chrome
    assert.equal(await page.locator('.receipt-print-head').isVisible(), false, 'the print heading is for paper only');
    await page.emulateMedia({ media: 'print' });
    for (const selector of ['.receipt-print-title', '.receipt-print-warning', '#resultSourceFile', '#resultSourceHash',
        '#resultConvertedAt', '#resultOutput', '#resultOutputHash', '#conversionNotes', '#conversionNotesHelp',
        'li.conversion-note[data-code="lineSpacing"]']) {
        assert.equal(await page.locator(selector).isVisible(), true, `${selector} is printed`);
    }
    assert.equal(await page.locator('.receipt-print-warning').textContent(), strings['receipt.notVerified']);
    assert.equal(await page.locator('#resultSourceHash').textContent(), `Kaynak SHA-256: ${sha256(docx)}`);
    for (const selector of ['.top-banner', '.rail', '#convert .eyebrow', '#merge', '#convert .ribbon-title', '#uploadZone', '#fileInfo', '#convertBtn',
        '#downloadBtn', '#saveNotesBtn', '#printNotesBtn', '#replaceSource', '#convertAnother', '#downloadSection .new-burst', '#downloadSection .success-icon',
        '.seal-row', '.footer-band', '#resultConverted']) {
        assert.equal(await page.locator(selector).isVisible(), false, `${selector} is not printed`);
    }
    const colors = await page.locator('.conversion-notes-tier-title').evaluate(el => {
        const style = getComputedStyle(el);
        return [style.color, style.backgroundColor];
    });
    assert.deepEqual(colors, ['rgb(0, 0, 0)', 'rgba(0, 0, 0, 0)'], 'black on white, no tint');
    assert.equal(await page.locator('li.conversion-note').first().evaluate(el => getComputedStyle(el).breakInside), 'avoid');

    // The print button opens the browser's print dialog
    await page.emulateMedia({ media: 'screen' });
    await page.evaluate(() => { window.__printed = 0; window.print = () => { window.__printed++; }; });
    await page.locator('#printNotesBtn').click();
    assert.equal(await page.evaluate(() => window.__printed), 1);
    assertClean(problems);
});

test('a petition lists what to check in the UYAP editor below its notes; a no-notes document with a tab stop lists it alone', async t => {
    const { page, problems } = await openPage(t);
    await convertFile(page, 'ekli-tablo-dilekcesi.docx', await petitions[2].build());
    assert.ok(await page.locator('#conversionNotes').isVisible(), 'the petition has notes');
    const checks = page.locator('#editorChecks');
    assert.ok(await checks.isVisible());
    const below = await page.evaluate(() => {
        const notes = document.getElementById('conversionNotes').getBoundingClientRect();
        return document.getElementById('editorChecks').getBoundingClientRect().top >= notes.bottom;
    });
    assert.ok(below, 'the checks are shown below the notes');
    const ids = () => page.locator('#editorChecksList > li.editor-check').evaluateAll(items => items.map(item => item.dataset.check));
    assert.deepEqual(await ids(), ['hangingIndent', 'tabStops', 'tableLayout', 'tableMergesBorders', 'automaticLists', 'dashNumbering']);
    const region = page.getByRole('region', { name: await page.evaluate(() => t('checks.title')) });
    assert.equal(await region.getAttribute('id'), 'editorChecks');

    // Printed with the receipt
    await page.emulateMedia({ media: 'print' });
    assert.ok(await checks.isVisible(), 'the checks are printed');
    assert.ok(await page.locator('li.editor-check[data-check="tableLayout"]').isVisible());
    await page.emulateMedia({ media: 'screen' });

    // A document with no notes but a tab stop shows the checks alone, and they follow the language
    await page.locator('#convertAnother').click();
    await convertFile(page, 'sekmeli.docx', await buildDocx('<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="2268"/></w:tabs></w:pPr>' +
        '<w:r><w:t>Davacı</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Ali Veli</w:t></w:r></w:p>'));
    assert.ok(!await page.locator('#conversionNotes').isVisible(), 'no notes');
    assert.ok(await checks.isVisible());
    assert.deepEqual(await ids(), ['tabStops']);
    const text = () => page.locator('li.editor-check .conversion-note-text').textContent();
    assert.equal(await text(), await page.evaluate(() => I18N_STRINGS.tr['checks.tabStops']));
    await page.locator('[data-set-lang="en"]').click();
    assert.equal(await text(), await page.evaluate(() => I18N_STRINGS.en['checks.tabStops']));
    assert.equal(await page.locator('#editorChecksTitle').textContent(), 'Check in the UYAP editor');

    // A plain document shows neither
    await page.locator('#convertAnother').click();
    await convertFile(page, 'duz.docx', await plainDocx());
    assert.ok(!await page.locator('#conversionNotes').isVisible());
    assert.ok(!await checks.isVisible());
    assertClean(problems);
});

/** The content.xml of a downloaded .udf: its text pool, and the text each of its runs points at */
async function readUdf(download) {
    const zip = await JSZip.loadAsync(await fs.readFile(await download.path()));
    const doc = new DOMParser().parseFromString(await zip.file('content.xml').async('string'), 'application/xml');
    const pool = doc.querySelector('content').textContent;
    const runs = [...doc.querySelectorAll('elements content')].map(run => {
        const start = Number(run.getAttribute('startOffset'));
        return pool.slice(start, start + Number(run.getAttribute('length')));
    });
    return { doc, pool, runs };
}

test('a PDF page with an annotation that never prints is drawn without animation frames, as in a tab in the background', async t => {
    const { page } = await openPage(t);
    await page.evaluate(() => { window.requestAnimationFrame = () => 0; });
    const scan = new PdfPage();
    scan.image(0, 0, 595.28, 841.89).annotate('/Subtype /Square /Rect [100 100 200 200] /C [1 0 0] /F 0');
    await page.locator('#fileInput').setInputFiles({ name: 'tarama.pdf', mimeType: 'application/pdf', buffer: buildPdf([scan]) });
    await page.locator('#convertBtn:enabled').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible', timeout: 20000 });
    assert.equal(await page.locator('.conversion-note[data-code="pdfScannedPages"]').count(), 1);
});

test('a PDF converts under the page\'s CSP: its text as text, a scanned page as a picture, pdf.js loaded only then', async t => {
    const { page, problems } = await openPage(t);
    const requests = [];
    page.on('request', request => {
        const { pathname } = new URL(request.url());
        if (pathname.startsWith('/js/')) requests.push(pathname);
    });

    const text = new PdfPage();
    text.centered(80, 'ÖRNEK İŞ MAHKEMESİ SAYIN HÂKİMLİĞİNE', { font: 'B' });
    text.paragraph(120, 'Davalı şirketin ığdır şubesinden alınan belgeler incelenmiş ve sözleşmenin feshine ilişkin ' +
        'ihtarnamenin süresinde gönderilmediği anlaşılmıştır.', { indent: 36 });
    // A chart of plain rectangles, drawn from the page
    [30, 55, 80, 45].forEach((height, i) => text.fill(100 + i * 50, 500 - height, 140 + i * 50, 500, '0.2 0.4 0.7'));
    const scan = new PdfPage();
    scan.image(0, 0, 595.28, 841.89);
    await page.locator('#fileInput').setInputFiles({ name: 'dava-dilekcesi.pdf', mimeType: 'application/pdf', buffer: buildPdf([text, scan]) });
    assert.deepEqual(requests, [], 'choosing a PDF loads nothing');

    await page.locator('#convertBtn:enabled').click();
    await page.locator('#downloadSection').waitFor({ state: 'visible' });
    assert.deepEqual(requests.sort(), ['/js/vendor/pdfjs/pdf.min.mjs', '/js/vendor/pdfjs/pdf.worker.min.mjs']);
    assert.equal(await page.locator('.conversion-note[data-code="pdfScannedPages"]').count(), 1);

    const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#downloadBtn').click()]);
    assert.equal(download.suggestedFilename(), 'dava-dilekcesi.udf');
    const { doc, pool, runs } = await readUdf(download);
    assert.ok(runs.includes('ÖRNEK İŞ MAHKEMESİ SAYIN HÂKİMLİĞİNE'));
    assert.match(pool, /ığdır şubesinden alınan belgeler incelenmiş ve sözleşmenin feshine/);

    // Each drawn from the page, not left blank
    const pictures = [...doc.querySelectorAll('elements image')].map(image => image.getAttribute('imageData'));
    assert.equal(pictures.length, 2);
    const drawn = [];
    for (const picture of pictures) drawn.push(await page.evaluate(async data => {
        const image = await createImageBitmap(new Blob([Uint8Array.from(atob(data), char => char.charCodeAt(0))]));
        const canvas = Object.assign(document.createElement('canvas'), { width: image.width, height: image.height });
        const context = canvas.getContext('2d');
        context.drawImage(image, 0, 0);
        const pixels = context.getImageData(0, 0, image.width, image.height).data;
        let count = 0;
        for (let i = 0; i < pixels.length; i += 4) if (pixels[i] < 250) count++;
        return { width: image.width, dark: count / (pixels.length / 4) };
    }, picture));
    const [chart, scanned] = drawn;
    assert.ok(chart.dark > 0.3, `the chart's bars are there (${chart.dark})`);
    assert.ok(scanned.width > 1000, `the scan is ${scanned.width}px wide`);
    assert.ok(scanned.dark > 0.2, `the scan's own pixels are there (${scanned.dark})`);
    assertClean(problems);
});

test('a PDF with a password is refused in the page\'s language, and the next file converts', async t => {
    const { page, problems } = await openPage(t, '?lang=en');
    const locked = buildPdf([new PdfPage().text(72, 80, 'Metin')], { locked: true });
    await page.locator('#fileInput').setInputFiles({ name: 'kilitli.pdf', mimeType: 'application/pdf', buffer: locked });
    await page.locator('#convertBtn:enabled').click();
    await page.locator('#errorMessage').waitFor({ state: 'visible' });
    assert.equal(await page.locator('#errorText').textContent(), await page.evaluate(() => t('error.pdfEncrypted')));

    await convertFile(page, 'dilekce.docx', await plainDocx());
    assert.equal(await page.locator('#errorMessage').isVisible(), false);
    assertClean(problems, { allowConsoleErrors: [/Conversion error/] });
});

test('two converted files merge in the order set by keyboard, and download as one .udf', async t => {
    const { page, problems } = await openPage(t);
    const files = [];
    for (const [name, text] of [['ek', 'Ek metni'], ['dava', 'Dava metni']]) {
        await convertFile(page, `${name}.docx`, await buildDocx(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`));
        const [download] = await Promise.all([page.waitForEvent('download'), page.locator('#downloadBtn').click()]);
        files.push({ name: `${name}.udf`, mimeType: 'application/octet-stream', buffer: await fs.readFile(await download.path()) });
        await page.locator('#convertAnother').click();
    }

    await page.locator('#mergeInput').setInputFiles(files);
    assert.deepEqual(await page.locator('#mergeList .merge-file-name').allTextContents(), ['ek.udf', 'dava.udf']);
    await page.locator('#mergeList li').nth(1).getByRole('button').first().focus();
    await page.keyboard.press('Enter');
    assert.deepEqual(await page.locator('#mergeList .merge-file-name').allTextContents(), ['dava.udf', 'ek.udf']);

    await page.locator('#mergeBtn').click();
    await page.locator('#mergeResult').waitFor({ state: 'visible' });
    assert.equal(await page.evaluate(() => document.activeElement?.id), 'mergeDownloadBtn');
    const [download] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Enter')]);
    assert.equal(download.suggestedFilename(), 'dava-birlesik.udf');
    const { doc, runs } = await readUdf(download);
    assert.deepEqual(runs.filter(run => run.trim()), ['Dava metni', 'Ek metni']);
    assert.equal(doc.querySelectorAll('page-break').length, 1);
    assertClean(problems);
});

test('a file saved again after it was chosen gets a message to choose it again, in both sections', async t => {
    const { page } = await openPage(t);
    const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'udf-changed-'));
    t.after(() => fs.rm(folder, { recursive: true, force: true }));
    const [docx, udf] = ['dilekce.docx', 'ek.udf'].map(name => path.join(folder, name));
    await fs.writeFile(docx, await buildDocx('<w:p><w:r><w:t>İlk hali</w:t></w:r></w:p>'));
    await fs.writeFile(udf, 'ilk hali');
    await page.locator('#fileInput').setInputFiles(docx);
    await page.locator('#mergeInput').setInputFiles([udf, udf]);
    await fs.writeFile(docx, await buildDocx('<w:p><w:r><w:t>Düzeltilmiş, daha uzun hali</w:t></w:r></w:p>'));
    await fs.writeFile(udf, 'düzeltilmiş hali');

    await page.locator('#convertBtn').click();
    await page.locator('#errorMessage').waitFor({ state: 'visible' });
    assert.match(await page.locator('#errorText').textContent(), /yeniden seçin/);
    await page.locator('#mergeBtn').click();
    await page.locator('#mergeError').waitFor({ state: 'visible' });
    assert.match(await page.locator('#mergeErrorText').textContent(), /ek\.udf, ek\.udf/);
});

test('a PDF dropped on the page opens nowhere, and one dropped on a result replaces it', async t => {
    const { page, problems } = await openPage(t);
    const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'udf-drop-'));
    t.after(() => fs.rm(folder, { recursive: true, force: true }));
    const pdf = path.join(folder, 'yeni.pdf');
    await fs.writeFile(pdf, buildPdf([new PdfPage().text(72, 700, 'Yeni belge metni')]));
    const session = await page.context().newCDPSession(page);
    const drop = async selector => {
        await page.locator(selector).scrollIntoViewIfNeeded();
        const box = await page.locator(selector).boundingBox();
        const at = { x: box.x + box.width / 2, y: box.y + box.height / 2, data: { items: [], files: [pdf], dragOperationsMask: 1 } };
        for (const type of ['dragEnter', 'dragOver', 'drop']) await session.send('Input.dispatchDragEvent', { type, ...at });
    };
    await convertFile(page, 'eski.docx', await buildDocx('<w:p><w:r><w:t>Eski belge</w:t></w:r></w:p>'));
    await drop('h1');
    await page.waitForTimeout(300);
    assert.equal(await page.evaluate(() => window.app.receipt.source.name), 'eski.docx');
    await drop('#resultSource');
    await page.waitForFunction(() => window.app.receipt?.source.name === 'yeni.pdf');
    assert.equal(page.context().pages().length, 1);
    assertClean(problems);
});
