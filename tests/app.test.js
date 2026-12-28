const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { buildDocx } = require('./helpers');
const { PAGE_URL, loadPage, fileOf, visible } = require('./helpers/page');

const ROOT = path.resolve(__dirname, '..');

const docxWith = text => buildDocx(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`);

/**
 * Replace the app's parsers with ones whose results the test hands over by hand.
 * Each parse(file) call is recorded with resolve/reject for its promise, and
 * `real(file)` runs a real parser of its own.
 */
function stubParser({ window, run }) {
    const calls = [];
    let notify = null;
    window.app.createParser = () => ({
        parse: file => new Promise((resolve, reject) => {
            calls.push({ file, resolve, reject });
            if (notify) notify();
        })
    });
    return {
        calls,
        real: file => run('new DocxParser()').parse(file),
        // Resolves once the parser has been called `count` times in all
        async called(count) {
            while (calls.length < count) await new Promise(resolve => { notify = resolve; });
            notify = null;
            return calls[count - 1];
        }
    };
}

/** Record what the download button hands to downloadBlob instead of saving it */
function captureDownloads({ window, run }) {
    window.__downloads = [];
    run('downloadBlob = (blob, filename) => window.__downloads.push({ blob, filename })');
    return window.__downloads;
}

async function udfText(blob) {
    const udf = await JSZip.loadAsync(await blob.arrayBuffer());
    return udf.file('content.xml').async('string');
}

// Let every timer and promise the app has pending run
const settle = () => new Promise(resolve => setTimeout(resolve, 20));

/** The page shows the empty upload state and no result, error or notes */
function assertEmptyUploadState(document) {
    assert.ok(visible(document.getElementById('uploadZone')), 'upload zone visible');
    assert.ok(!visible(document.getElementById('fileInfo')), 'file row hidden');
    assert.ok(!visible(document.getElementById('progressContainer')), 'progress hidden');
    assert.ok(!visible(document.getElementById('downloadSection')), 'no download section');
    assert.ok(!visible(document.getElementById('conversionNotes')), 'no notes');
    assert.equal(document.querySelectorAll('#conversionNotesList *').length, 0);
    assert.ok(!visible(document.getElementById('errorMessage')), 'no error');
    const convertBtn = document.getElementById('convertBtn');
    assert.ok(visible(convertBtn), 'convert button visible');
    assert.equal(convertBtn.disabled, true, 'convert button disabled');
    assert.equal(document.getElementById('progressFill').style.width, '0%', 'bar reset');
    assert.equal(document.getElementById('progressBar').getAttribute('aria-valuenow'), '0');
}

test('app.js waits on no artificial delays, and utils.js no longer has sleep()', () => {
    const app = fs.readFileSync(path.join(ROOT, 'js/app.js'), 'utf8');
    assert.doesNotMatch(app, /\bsleep\(/);
    const utils = fs.readFileSync(path.join(ROOT, 'js/utils.js'), 'utf8');
    assert.doesNotMatch(utils, /function sleep\b/);
});

test('removing the file mid-conversion cancels it: a result that arrives later is dropped', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const docx = await docxWith('Dilekçe A');

    window.app.processFile(fileOf('a.docx', docx));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    assert.ok(visible(document.getElementById('progressContainer')));
    assert.ok(!visible(document.getElementById('convertBtn')));

    // KALDIR stays usable during the conversion
    const remove = document.getElementById('removeFile');
    assert.ok(visible(document.getElementById('fileInfo')));
    assert.equal(remove.disabled, false);
    remove.click();
    assertEmptyUploadState(document);

    call.resolve(await parser.real(call.file));
    await conversion;
    await settle();

    assertEmptyUploadState(document);
    assert.equal(window.app.convertedBlob, null);
    assert.equal(window.app.selectedFile, null);
    assert.equal(window.app.outputFilename, 'a.udf', 'left as the file selection set it');
    assert.deepEqual(page.errors, []);
});

test('a parse that fails after its file was removed shows no error', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    document.getElementById('removeFile').click();

    const failure = new Error('Invalid or corrupted DOCX file');
    failure.code = 'corrupt';
    call.reject(failure);
    await conversion;
    await settle();

    assertEmptyUploadState(document);
    assert.equal(document.getElementById('errorText').textContent, page.strings.tr['error.default'],
        'the error text was never set');
    assert.deepEqual(page.errors, [], 'nothing logged for a conversion nobody is waiting for');
});

test('removing file A mid-conversion and choosing B: A never shows, and B converts to B.udf with B\'s text', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    const conversionA = window.app.handleConvert();
    const callA = await parser.called(1);

    document.getElementById('removeFile').click();
    window.app.processFile(fileOf('b.docx', await docxWith('Dilekçe B')));
    assert.equal(document.getElementById('fileName').textContent, 'b.docx');

    // A finishes while B waits to be converted: nothing of A appears
    callA.resolve(await parser.real(callA.file));
    await conversionA;
    await settle();
    assert.ok(!visible(document.getElementById('downloadSection')));
    assert.ok(!visible(document.getElementById('progressContainer')));
    assert.ok(visible(document.getElementById('fileInfo')));
    assert.equal(document.getElementById('convertBtn').disabled, false);
    assert.equal(window.app.convertedBlob, null);

    const conversionB = window.app.handleConvert();
    const callB = await parser.called(2);
    assert.equal(callB.file.name, 'b.docx');
    callB.resolve(await parser.real(callB.file));
    await conversionB;

    assert.ok(visible(document.getElementById('downloadSection')));
    document.getElementById('downloadBtn').click();
    assert.equal(downloads.length, 1);
    assert.equal(downloads[0].filename, 'b.udf');
    const xml = await udfText(downloads[0].blob);
    assert.match(xml, /Dilekçe B/);
    assert.doesNotMatch(xml, /Dilekçe A/);
});

test('a result for a removed file that arrives while the next file converts is dropped too', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    const conversionA = window.app.handleConvert();
    const callA = await parser.called(1);
    document.getElementById('removeFile').click();

    window.app.processFile(fileOf('b.docx', await docxWith('Dilekçe B')));
    const conversionB = window.app.handleConvert();
    const callB = await parser.called(2);

    callA.resolve(await parser.real(callA.file));
    await conversionA;
    await settle();
    assert.ok(!visible(document.getElementById('downloadSection')), 'A is not shown');
    assert.ok(visible(document.getElementById('progressContainer')), 'B is still converting');
    assert.equal(window.app.convertedBlob, null);

    callB.resolve(await parser.real(callB.file));
    await conversionB;
    assert.ok(visible(document.getElementById('downloadSection')));
    document.getElementById('downloadBtn').click();
    assert.equal(downloads[0].filename, 'b.udf');
    assert.match(await udfText(downloads[0].blob), /Dilekçe B/);
});

test('each conversion gets its own parser and generator, so a discarded run cannot touch the next one', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parsers = [];
    const generators = [];
    const { createParser, createGenerator } = window.app;
    let parseStarted;
    const aParsing = new Promise(resolve => { parseStarted = resolve; });
    window.app.createParser = () => {
        const parser = createParser.call(window.app);
        const parse = parser.parse.bind(parser);
        parser.parse = file => { const result = parse(file); parseStarted(); return result; };
        parsers.push(parser);
        return parser;
    };
    window.app.createGenerator = () => { const generator = createGenerator.call(window.app); generators.push(generator); return generator; };
    const downloads = captureDownloads(page);

    // A's real parse is still running when B's starts: both run at once
    const bigA = await buildDocx(Array.from({ length: 300 }, (_, i) => `<w:p><w:r><w:t>Dilekçe A ${i}</w:t></w:r></w:p>`).join(''));
    window.app.processFile(fileOf('a.docx', bigA));
    const docxB = await docxWith('Dilekçe B');
    const conversionA = window.app.handleConvert();
    await aParsing;
    document.getElementById('removeFile').click();
    window.app.processFile(fileOf('b.docx', docxB));
    const conversionB = window.app.handleConvert();
    await Promise.all([conversionA, conversionB]);

    assert.equal(new Set(parsers).size, 2);
    assert.equal(new Set(generators).size, 2);
    assert.ok(visible(document.getElementById('downloadSection')));
    document.getElementById('downloadBtn').click();
    assert.equal(downloads.length, 1);
    assert.equal(downloads[0].filename, 'b.udf');
    const xml = await udfText(downloads[0].blob);
    assert.match(xml, /Dilekçe B/);
    assert.doesNotMatch(xml, /Dilekçe A/);
});

test('"convert another" also drops a conversion still running', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    window.app.handleConvertAnother();

    call.resolve(await parser.real(call.file));
    await conversion;
    await settle();
    assertEmptyUploadState(document);
    assert.equal(window.app.convertedBlob, null);
});

test('the progress bar and stage text are exposed to assistive technology, in both languages', async () => {
    const { document, strings } = await loadPage({ app: true });
    const bar = document.getElementById('progressBar');
    assert.equal(bar.getAttribute('role'), 'progressbar');
    assert.equal(bar.getAttribute('aria-valuemin'), '0');
    assert.equal(bar.getAttribute('aria-valuemax'), '100');
    assert.equal(bar.getAttribute('aria-valuenow'), '0');
    assert.ok(bar.contains(document.getElementById('progressFill')));
    assert.equal(document.getElementById('progressText').getAttribute('role'), 'status');

    assert.ok(strings.tr['progress.label'] && strings.en['progress.label']);
    assert.notEqual(strings.tr['progress.label'], strings.en['progress.label']);
    assert.equal(bar.getAttribute('aria-label'), strings.tr['progress.label']);
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(bar.getAttribute('aria-label'), strings.en['progress.label']);
});

test('the status region is shown empty and gets the first stage a frame later, so it is announced', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const parser = stubParser(page);
    const text = document.getElementById('progressText');

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    const conversion = window.app.handleConvert();
    assert.ok(visible(document.getElementById('progressContainer')));
    assert.equal(text.textContent, '', 'empty when it appears');

    // A language change in that frame leaves it empty too
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(text.textContent, '');

    const call = await parser.called(1);
    assert.equal(text.textContent, strings.en['progress.parsing'], 'filled before the parse starts');
    call.resolve(await parser.real(call.file));
    await conversion;
    assert.ok(visible(document.getElementById('downloadSection')));
});

test('each real step shows its stage, and aria-valuenow follows the bar', async () => {
    const page = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    const { window, document, strings } = page;
    const bar = document.getElementById('progressBar');
    const fill = document.getElementById('progressFill');
    const text = document.getElementById('progressText');
    const seen = [];
    const snapshot = step => seen.push({ step, text: text.textContent, now: bar.getAttribute('aria-valuenow'), width: fill.style.width });

    const { createParser, createGenerator } = window.app;
    window.app.createParser = () => {
        const parser = createParser.call(window.app);
        const parse = parser.parse.bind(parser);
        parser.parse = file => { snapshot('parse'); return parse(file); };
        return parser;
    };
    window.app.createGenerator = () => {
        const generator = createGenerator.call(window.app);
        const generate = generator.generate.bind(generator);
        generator.generate = doc => { snapshot('generate'); return generate(doc); };
        return generator;
    };

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    await window.app.handleConvert();
    snapshot('done');

    assert.deepEqual(seen, [
        { step: 'parse', text: strings.en['progress.parsing'], now: '33', width: '33%' },
        { step: 'generate', text: strings.en['progress.converting'], now: '67', width: '67%' },
        { step: 'done', text: strings.en['progress.complete'], now: '100', width: '100%' }
    ]);
    assert.ok(visible(document.getElementById('downloadSection')));

    // "Convert another" puts the bar back at zero
    document.getElementById('convertAnother').click();
    assert.equal(bar.getAttribute('aria-valuenow'), '0');
    assert.equal(fill.style.width, '0%');
});

test('a successful conversion moves focus to the download button', async () => {
    const { window, document } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    document.getElementById('convertBtn').focus();
    await window.app.handleConvert();

    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(document.activeElement, document.getElementById('downloadBtn'));
});

test('a failed conversion shows the alert and leaves focus on the convert button', async () => {
    const { window, document } = await loadPage({ app: true });
    window.app.processFile(fileOf('bozuk.docx', 'this is not a zip archive'));
    await window.app.handleConvert();

    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(document.getElementById('errorMessage').getAttribute('role'), 'alert');
    assert.ok(visible(document.getElementById('convertBtn')));
    assert.equal(document.activeElement, document.getElementById('convertBtn'));
});

/** Choose `file` through the file input, the way the browse dialog does */
function chooseFile(window, document, file) {
    const input = document.getElementById('fileInput');
    Object.defineProperty(input, 'files', { configurable: true, value: [file] });
    input.dispatchEvent(new window.Event('change'));
}

/** Drop `file` onto the upload zone */
function dropFile(window, document, ...files) {
    const drop = new window.Event('drop', { bubbles: true, cancelable: true });
    Object.defineProperty(drop, 'dataTransfer', { value: { files } });
    document.getElementById('uploadZone').dispatchEvent(drop);
}

test('choosing a valid file, by the file input or by a drop, moves focus to the convert button', async () => {
    const { window, document } = await loadPage({ app: true });
    const input = document.getElementById('fileInput');
    input.focus();
    chooseFile(window, document, fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    assert.ok(!visible(document.getElementById('uploadZone')));
    assert.equal(document.activeElement, document.getElementById('convertBtn'));

    // A file that isn't a .docx keeps the upload zone, and focus with it
    document.getElementById('removeFile').click();
    assert.equal(document.activeElement, input);
    chooseFile(window, document, fileOf('notlar.txt', 'metin'));
    assert.ok(visible(document.getElementById('uploadZone')));
    assert.equal(document.activeElement, input);

    // A drop moves no focus of its own; the page was on <body>
    input.blur();
    assert.equal(document.activeElement, document.body);
    dropFile(window, document, fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    assert.ok(visible(document.getElementById('fileInfo')));
    assert.equal(document.activeElement, document.getElementById('convertBtn'));
});

test('KALDIR / REMOVE, before or during a conversion, moves focus to the file input; during one, focus is on it', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const input = document.getElementById('fileInput');
    const remove = document.getElementById('removeFile');

    // Before a conversion
    chooseFile(window, document, fileOf('a.docx', await docxWith('Dilekçe A')));
    remove.focus();
    remove.click();
    assert.equal(document.activeElement, input);

    // During one: the hidden convert button hands focus to KALDIR, which cancels the run
    chooseFile(window, document, fileOf('a.docx', await docxWith('Dilekçe A')));
    assert.equal(document.activeElement, document.getElementById('convertBtn'));
    const conversion = window.app.handleConvert();
    assert.equal(document.activeElement, remove);
    const call = await parser.called(1);
    assert.equal(document.activeElement, remove, 'still there while the parse runs');
    remove.click();
    assert.equal(document.activeElement, input);

    call.resolve(await parser.real(call.file));
    await conversion;
    await settle();
    assert.equal(document.activeElement, input, 'the dropped result moves nothing');
});

test('"convert another" moves focus to the file input', async () => {
    const { window, document } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    await window.app.handleConvert();
    const another = document.getElementById('convertAnother');
    another.focus();
    another.click();
    assert.equal(document.activeElement, document.getElementById('fileInput'));
});

test('focus moved out of the converter during a conversion stays there when it succeeds or fails', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const toggle = document.querySelector('[data-set-lang="en"]');

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    let conversion = window.app.handleConvert();
    let call = await parser.called(1);
    toggle.focus();
    call.resolve(await parser.real(call.file));
    await conversion;
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(document.activeElement, toggle, 'success leaves it on the toggle');

    // Moved there before the run (a replacement started with focus elsewhere) counts too
    window.app.handleConvertAnother();
    window.app.processFile(fileOf('b.docx', await docxWith('Dilekçe B')));
    toggle.focus();
    conversion = window.app.handleConvert();
    assert.equal(document.activeElement, toggle);
    call = await parser.called(2);
    call.reject(new Error('bozuk'));
    await conversion;
    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(document.activeElement, toggle, 'failure leaves it on the toggle');
});

/**
 * Convert with the stub parser returning `findings`, recording the result status's text at the
 * moment the result section is revealed
 */
async function convertWithFindings(page, findings) {
    const { window, document } = page;
    const status = document.getElementById('resultStatus');
    const section = document.getElementById('downloadSection');
    const parser = stubParser(page);
    const atReveal = [];
    const observer = new window.MutationObserver(() => {
        if (visible(section) && atReveal.length === 0) atReveal.push(status.textContent);
    });
    observer.observe(section, { attributes: true, attributeFilter: ['class'] });

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    call.resolve(await parsedWith(parser, call, findings));
    await conversion;
    observer.disconnect();
    return { status, atReveal };
}

const FINDINGS = [
    { code: 'comments', count: 2, examples: [] },
    { code: 'hiddenText', count: 1, examples: ['gizli'] },
    { code: 'headersFooters', count: 1, examples: [] }
];

test('success is announced once: the result status is revealed empty and filled a frame later, with the number of notes', async () => {
    const page = await loadPage({ app: true });
    const { document, strings } = page;
    const { status, atReveal } = await convertWithFindings(page, FINDINGS);

    assert.equal(status.getAttribute('role'), 'status');
    assert.ok(document.getElementById('downloadSection').contains(status));
    assert.deepEqual(atReveal, [''], 'empty when revealed');
    assert.equal(status.textContent, 'Dönüştürme tamamlandı. Bu dönüşümle ilgili 3 not var.');
    assert.equal(document.querySelectorAll('#conversionNotesList li.conversion-note').length, 3);
    assert.equal(document.activeElement, document.getElementById('downloadBtn'));

    // The language toggle rewrites the sentence in one step, never emptying the region
    const seen = [];
    const observer = new page.window.MutationObserver(() => seen.push(status.textContent));
    observer.observe(status, { childList: true, characterData: true, subtree: true });
    document.querySelector('[data-set-lang="en"]').click();
    await settle();
    observer.disconnect();
    assert.equal(status.textContent, 'Conversion complete. 3 notes on this conversion.');
    assert.deepEqual(seen, [strings.en['result.announceNotes'].replace('{count}', '3')]);

    // The visible success line is not read a second time
    assert.equal(document.querySelector('#downloadSection .success-text').getAttribute('aria-hidden'), 'true');

    // Dropping the result empties the status, so the next result is announced again
    document.getElementById('convertAnother').click();
    assert.equal(status.textContent, '');
    assert.equal(status.dataset.i18n, undefined);
});

test('the announcement names one note in the singular, and a clean conversion says just that it is complete', async () => {
    const one = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    const single = await convertWithFindings(one, [FINDINGS[0]]);
    assert.deepEqual(single.atReveal, ['']);
    assert.equal(single.status.textContent, 'Conversion complete. 1 note on this conversion.');
    one.document.querySelector('[data-set-lang="tr"]').click();
    assert.equal(single.status.textContent, 'Dönüştürme tamamlandı. Bu dönüşümle ilgili 1 not var.');

    const clean = await loadPage({ app: true });
    const none = await convertWithFindings(clean, []);
    assert.deepEqual(none.atReveal, ['']);
    assert.equal(none.status.textContent, 'Dönüştürme tamamlandı.');
    clean.document.querySelector('[data-set-lang="en"]').click();
    assert.equal(none.status.textContent, 'Conversion complete.');
});

test('a result dropped in the frame before its announcement is never announced', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const status = document.getElementById('resultStatus');
    const section = document.getElementById('downloadSection');
    const observer = new window.MutationObserver(() => {
        if (visible(section)) window.app.handleConvertAnother();
    });
    observer.observe(section, { attributes: true, attributeFilter: ['class'] });

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    call.resolve(await parsedWith(parser, call, FINDINGS));
    await conversion;
    observer.disconnect();
    assert.equal(status.textContent, '');
    assertEmptyUploadState(document);
});

test('the notes are a labelled region, in no live region, and the loop\'s buttons are type="button"', async () => {
    const { document, strings } = await loadPage({ app: true });
    const notes = document.getElementById('conversionNotes');
    assert.equal(notes.getAttribute('role'), 'region');
    assert.equal(notes.getAttribute('aria-labelledby'), 'conversionNotesTitle');
    assert.equal(document.getElementById('conversionNotesTitle').textContent, strings.tr['notes.title']);
    for (let el = notes; el; el = el.parentElement) {
        assert.ok(!['status', 'alert', 'log'].includes(el.getAttribute('role')), `${el.id || el.localName} has no live role`);
        assert.ok(!el.hasAttribute('aria-live'), `${el.id || el.localName} has no aria-live`);
    }
    for (const id of ['removeFile', 'convertBtn', 'downloadBtn', 'saveNotesBtn', 'printNotesBtn', 'convertAnother', 'replaceSource']) {
        assert.equal(document.getElementById(id).getAttribute('type'), 'button', id);
    }
});

// Source lines of the result, as shown
const sourceLines = document => ['resultSourceFile', 'resultConverted', 'resultOutput']
    .map(id => document.getElementById(id).textContent);

const MOMENT_OPTIONS = {
    dateTime: { year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' },
    time: { hour: '2-digit', minute: '2-digit', second: '2-digit' }
};
const moment = (style, ms, lang) => new Intl.DateTimeFormat(lang, MOMENT_OPTIONS[style]).format(ms);

// Midday UTC, so these are 21 November in any time zone within ±11 hours
const REVISION_1 = Date.UTC(2026, 10, 21, 12, 3, 9);
const REVISION_2 = Date.UTC(2026, 10, 21, 12, 41, 37);
const CONVERTED_AT = Date.UTC(2026, 10, 21, 12, 45, 2);

/** A stub-parser result for `call`: the real parse of its file, with the given findings */
async function parsedWith(parser, call, findings) {
    return { ...(await parser.real(call.file)), findings };
}

/** Choose `file` in the replace picker, the way the browser does after the button opens it */
function pickReplacement(window, document, file) {
    const input = document.getElementById('replaceInput');
    Object.defineProperty(input, 'files', { configurable: true, value: file ? [file] : [] });
    input.dispatchEvent(new window.Event('change'));
}

test('the result names its source file, size, last-modified time, conversion time and .udf name, in TR and then EN', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings, run } = page;
    run(`Date.now = () => ${CONVERTED_AT}`);
    const docx = await docxWith('Dilekçe metni');

    window.app.processFile(fileOf('dilekce.docx', docx, REVISION_1));
    await window.app.handleConvert();
    assert.ok(visible(document.getElementById('downloadSection')));

    const expected = lang => [
        strings[lang]['result.source']
            .replace('{name}', 'dilekce.docx')
            .replace('{size}', run(`formatFileSize(${docx.length})`))
            .replace('{modified}', moment('dateTime', REVISION_1, lang)),
        strings[lang]['result.converted'].replace('{time}', moment('time', CONVERTED_AT, lang)),
        strings[lang]['result.output'].replace('{output}', 'dilekce.udf')
    ];
    assert.deepEqual(sourceLines(document), expected('tr'));
    assert.match(sourceLines(document)[0], /^Kaynak: dilekce\.docx \(.+ KB, değiştirilme 21\.11\.2026 \d\d:\d\d:09\)$/);
    assert.equal(sourceLines(document)[2], 'İndirilecek: dilekce.udf');

    // The language toggle writes the lines, and their times, again while the result is shown
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(sourceLines(document), expected('en'));
    assert.match(sourceLines(document)[0], /^Source: dilekce\.docx \(.+ KB, modified 11\/21\/2026, \d\d:\d\d:09 [AP]M\)$/);
    document.querySelector('[data-set-lang="tr"]').click();
    assert.deepEqual(sourceLines(document), expected('tr'));

    // Plain text read with the result, in no live region of its own
    const source = document.getElementById('resultSource');
    assert.ok(document.getElementById('downloadSection').contains(source));
    for (let el = source; el; el = el.parentElement) {
        assert.ok(!el.hasAttribute('role') && !el.hasAttribute('aria-live'), `${el.id || el.localName} is no live region`);
    }
});

test('the values come from the file the run converted, not the file selected when the result shows', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    // Mid-run, the app's selected file is swapped without a new run (no UI does this; it checks the capture)
    window.app.selectedFile = fileOf('baska.docx', await docxWith('Başka'), REVISION_2);
    call.resolve(await parser.real(call.file));
    await conversion;
    assert.match(sourceLines(document)[0], /dilekce\.docx/);
    assert.match(sourceLines(document)[0], new RegExp(moment('dateTime', REVISION_1, 'tr').replace(/\./g, '\\.')));
    assert.equal(sourceLines(document)[2], 'İndirilecek: dilekce.udf');
});

test('a file without a last-modified time gets a source line without one', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni')));
    await window.app.handleConvert();
    assert.match(sourceLines(document)[0], /^Kaynak: dilekce\.docx \([\d.]+(?:,\d+)? KB\)$/);
    assert.equal(document.getElementById('resultSourceFile').dataset.i18n, 'result.sourceUndated');
    assert.ok(strings.en['result.sourceUndated']);
});

test('sizes are written the way the page\'s language does, and again when it changes', async () => {
    const { window, document, run } = await loadPage({ app: true });
    const sizes = () => run('[0, 500, 1536, 1572864, 37417].map(formatFileSize)').join(' | ');
    assert.equal(sizes(), '0 bayt | 500 bayt | 1,5 KB | 1,5 MB | 36,54 KB');
    const file = fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1);
    file.size = 1536;
    window.app.processFile(file);
    assert.equal(document.getElementById('fileSize').textContent, '1,5 KB');
    await window.app.handleConvert();
    assert.ok(run('buildReceipt(window.app.receipt)').includes('(1,5 KB, '));
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(sizes(), '0 bytes | 500 bytes | 1.5 KB | 1.5 MB | 36.54 KB');
    assert.equal(document.getElementById('fileSize').textContent, '1.5 KB');
    assert.ok(sourceLines(document)[0].includes('(1.5 KB, '));
    assert.ok(run('buildReceipt(window.app.receipt)').includes('(1.5 KB, '));
});

test('a file name with markup in it is shown as literal text', async () => {
    const { window, document } = await loadPage({ app: true });
    const name = '<img src=x onerror=alert(1)>.docx';
    window.app.processFile(fileOf(name, await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();

    assert.ok(visible(document.getElementById('downloadSection')));
    assert.ok(sourceLines(document)[0].includes(name));
    assert.equal(sourceLines(document)[2], 'İndirilecek: <img src=x onerror=alert(1)>.udf');
    assert.equal(document.querySelectorAll('#downloadSection img').length, 0);
    document.querySelector('[data-set-lang="en"]').click();
    assert.ok(sourceLines(document)[0].includes(name));
    assert.equal(document.querySelectorAll('#downloadSection img').length, 0);
});

test('"replace source" with a same-name revision drops the old download and notes at once, then shows only the new one', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe eski sürüm'), REVISION_1));
    const first = window.app.handleConvert();
    const call1 = await parser.called(1);
    call1.resolve(await parsedWith(parser, call1, [{ code: 'comments', count: 2, examples: [] }]));
    await first;
    assert.ok(visible(document.getElementById('conversionNotes')));
    const oldSource = sourceLines(document)[0];

    // The revision: same name, new text, later last-modified time, chosen through the picker
    pickReplacement(window, document, fileOf('dilekce.docx', await docxWith('Dilekçe yeni sürüm'), REVISION_2));

    // Before the new conversion resolves, nothing of the old result is left
    const call2 = await parser.called(2);
    assert.equal(call2.file.lastModified, REVISION_2);
    assert.ok(!visible(document.getElementById('downloadSection')), 'old download gone');
    assert.equal(window.app.convertedBlob, null);
    assert.ok(!visible(document.getElementById('conversionNotes')), 'old notes gone');
    assert.equal(document.querySelectorAll('#conversionNotesList *').length, 0);
    assert.deepEqual(sourceLines(document), ['', '', ''], 'old source line gone');
    assert.ok(visible(document.getElementById('progressContainer')), 'the new conversion runs with its progress');
    assert.ok(!visible(document.getElementById('convertBtn')));
    assert.equal(document.getElementById('fileName').textContent, 'dilekce.docx');

    call2.resolve(await parsedWith(parser, call2, []));
    await untilResult(window);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(document.activeElement, document.getElementById('downloadBtn'));
    assert.ok(!visible(document.getElementById('conversionNotes')), 'the new result has no notes');
    assert.notEqual(sourceLines(document)[0], oldSource);
    assert.ok(sourceLines(document)[0].includes(moment('dateTime', REVISION_2, 'tr')));
    assert.ok(!sourceLines(document)[0].includes(moment('dateTime', REVISION_1, 'tr')));

    document.getElementById('downloadBtn').click();
    assert.equal(downloads.length, 1);
    assert.equal(downloads[0].filename, 'dilekce.udf');
    const xml = await udfText(downloads[0].blob);
    assert.match(xml, /Dilekçe yeni sürüm/);
    assert.doesNotMatch(xml, /eski sürüm/);
    assert.deepEqual(page.errors, []);
});

test('the replace button empties its picker before opening it, so the same file name counts as a new choice', async () => {
    const { window, document } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();

    const input = document.getElementById('replaceInput');
    let opened = 0;
    input.click = () => { opened++; };
    let cleared = false;
    Object.defineProperty(input, 'value', { configurable: true, get: () => '', set: value => { cleared = value === ''; } });
    document.getElementById('replaceSource').click();
    assert.equal(opened, 1);
    assert.ok(cleared);
    assert.equal(input.getAttribute('type'), 'file');
    assert.equal(input.getAttribute('accept'), '.docx,.pdf');
});

test('replacing with a file whose conversion fails shows the error and none of the old result', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();
    assert.ok(visible(document.getElementById('downloadSection')));

    // word/document.xml cut off mid-run
    const zip = await JSZip.loadAsync(await docxWith('Dilekçe metni'));
    zip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Dilek');
    const broken = await zip.generateAsync({ type: 'nodebuffer' });
    await window.app.replaceSource(fileOf('dilekce.docx', broken, REVISION_2));

    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.corrupt']);
    assert.ok(!visible(document.getElementById('downloadSection')));
    assert.equal(window.app.convertedBlob, null);
    assert.deepEqual(sourceLines(document), ['', '', '']);
    assert.ok(visible(document.getElementById('convertBtn')));
    assert.equal(document.getElementById('convertBtn').disabled, false);
    assert.ok(visible(document.getElementById('fileInfo')), 'the new file stays selected');
    assert.equal(window.app.selectedFile.lastModified, REVISION_2);
    assert.equal(document.activeElement, document.getElementById('convertBtn'));
});

test('cancelling the replace picker leaves the result alone; a non-.docx replacement keeps it and says why', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();
    const blob = window.app.convertedBlob;
    const lines = sourceLines(document);

    // The picker opens and is closed with no file: no change event, or one with no files
    document.getElementById('replaceSource').click();
    pickReplacement(window, document, null);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(window.app.convertedBlob, blob);
    assert.deepEqual(sourceLines(document), lines);
    assert.ok(!visible(document.getElementById('errorMessage')));

    pickReplacement(window, document, fileOf('notlar.txt', 'düz metin', REVISION_2));
    await settle();
    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.invalidType']);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(window.app.convertedBlob, blob);
    assert.deepEqual(sourceLines(document), lines);
    document.getElementById('downloadBtn').click();
    assert.equal(downloads[0].filename, 'dilekce.udf');
    assert.match(await udfText(downloads[0].blob), /Dilekçe metni/);
});

// A file of a format people pick by mistake gets a message naming the fix, in any case;
// anything else that isn't a .docx or .pdf gets the generic one
const REFUSED_NAMES = [
    ['dilekce.doc', 'error.legacyDoc'],
    ['DILEKCE.DOC', 'error.legacyDoc'],
    ['dilekce.docm', 'error.otherWordFormat'],
    ['sablon.dotx', 'error.otherWordFormat'],
    ['sablon.dotm', 'error.otherWordFormat'],
    ['SABLON.DOT', 'error.otherWordFormat'],
    ['dilekce.odt', 'error.otherTextFormat'],
    ['dilekce.rtf', 'error.otherTextFormat'],
    ['dilekce.udf', 'error.alreadyUdf'],
    ['notlar.txt', 'error.invalidType'],
    ['dilekce', 'error.invalidType'],
    ['doc', 'error.invalidType'],
    ['dilekce.doc.zip', 'error.invalidType']
];

test('of several files dropped together the first is taken, and a status line says so until it is removed or converted', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    const note = document.getElementById('fileNote');
    const [first, second] = [fileOf('dilekce.docx', await docxWith('Dilekçe metni')), fileOf('ek.pdf', 'not read')];
    assert.equal(note.getAttribute('role'), 'status');

    dropFile(window, document, first);
    assert.equal(note.textContent, '', 'one file needs no message');
    dropFile(window, document, first, second);
    assert.equal(window.app.selectedFile, first);
    assert.equal(note.textContent, strings.tr['file.onlyOne'].replace('{name}', 'dilekce.docx'));
    assert.ok(!visible(document.getElementById('errorMessage')), 'not an error');
    assert.equal(document.getElementById('convertBtn').disabled, false);
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(note.textContent, strings.en['file.onlyOne'].replace('{name}', 'dilekce.docx'));

    document.getElementById('removeFile').click();
    assert.equal(note.textContent, '');
    dropFile(window, document, first, second);
    await window.app.handleConvert();
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.equal(note.textContent, '');

    // UDF files belong in the merge section, which the message for one says
    document.getElementById('convertAnother').click();
    dropFile(window, document, fileOf('bir.udf', 'not read'), fileOf('iki.udf', 'not read'));
    assert.equal(document.getElementById('errorText').textContent, strings.en['error.alreadyUdf']);
    assert.equal(note.textContent, '');
});

test('a refused file, chosen or dropped, gets the message for its format and is never read', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const parser = stubParser(page);
    const errorText = document.getElementById('errorText');

    for (const [name, key] of REFUSED_NAMES) {
        for (const [how, pick] of [['chosen', chooseFile], ['dropped', dropFile]]) {
            document.getElementById('errorMessage').classList.add('hidden');
            pick(window, document, fileOf(name, 'not read'));
            assert.ok(visible(document.getElementById('errorMessage')), `${name} ${how}`);
            assert.equal(errorText.textContent, strings.tr[key], `${name} ${how}`);
            assert.ok(visible(document.getElementById('uploadZone')), `${name} ${how}: upload zone stays`);
            assert.equal(window.app.selectedFile, null, `${name} ${how}: not selected`);
        }
    }
    await settle();
    assert.equal(parser.calls.length, 0, 'no refused file was parsed');
});

test('a refused replacement gets the message for its format and leaves the result in place', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();
    const blob = window.app.convertedBlob;
    const lines = sourceLines(document);
    const notes = document.getElementById('conversionNotes').innerHTML;

    for (const [name, key] of REFUSED_NAMES) {
        pickReplacement(window, document, fileOf(name, 'not read', REVISION_2));
        await settle();
        assert.ok(visible(document.getElementById('errorMessage')), name);
        assert.equal(document.getElementById('errorText').textContent, strings.tr[key], name);
        assert.ok(visible(document.getElementById('downloadSection')), `${name}: download stays`);
        assert.equal(window.app.convertedBlob, blob, `${name}: result stays`);
        assert.deepEqual(sourceLines(document), lines, `${name}: source line stays`);
        assert.equal(document.getElementById('conversionNotes').innerHTML, notes, `${name}: notes stay`);
        assert.equal(window.app.selectedFile.lastModified, REVISION_1, `${name}: not selected`);
    }
    document.getElementById('downloadBtn').click();
    assert.equal(downloads[0].filename, 'dilekce.udf');
    assert.match(await udfText(downloads[0].blob), /Dilekçe metni/);
});

test('replacing again while a replacement still converts drops the earlier one', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const downloads = captureDownloads(page);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe A'), REVISION_1));
    const first = window.app.handleConvert();
    const callA = await parser.called(1);
    callA.resolve(await parser.real(callA.file));
    await first;

    window.app.replaceSource(fileOf('dilekce.docx', await docxWith('Dilekçe B'), REVISION_2));
    const callB = await parser.called(2);
    window.app.replaceSource(fileOf('dilekce.docx', await docxWith('Dilekçe C'), CONVERTED_AT));
    const callC = await parser.called(3);

    // B finishes first: it is stale and shows nothing
    callB.resolve(await parsedWith(parser, callB, [{ code: 'comments', count: 1, examples: [] }]));
    await settle();
    assert.ok(!visible(document.getElementById('downloadSection')));
    assert.equal(window.app.convertedBlob, null);
    assert.deepEqual(sourceLines(document), ['', '', '']);
    assert.ok(visible(document.getElementById('progressContainer')), 'C still converts');

    callC.resolve(await parsedWith(parser, callC, []));
    await untilResult(window);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.ok(!visible(document.getElementById('conversionNotes')), 'B\'s notes never show');
    assert.ok(sourceLines(document)[0].includes(moment('dateTime', CONVERTED_AT, 'tr')));
    document.getElementById('downloadBtn').click();
    assert.equal(downloads.length, 1);
    const xml = await udfText(downloads[0].blob);
    assert.match(xml, /Dilekçe C/);
    assert.doesNotMatch(xml, /Dilekçe [AB]/);

    // A failing stale run reports nothing either
    window.app.replaceSource(fileOf('dilekce.docx', await docxWith('Dilekçe D'), REVISION_1));
    const callD = await parser.called(4);
    window.app.replaceSource(fileOf('dilekce.docx', await docxWith('Dilekçe E'), REVISION_2));
    const callE = await parser.called(5);
    callD.reject(Object.assign(new Error('Invalid or corrupted DOCX file'), { code: 'corrupt' }));
    await settle();
    assert.ok(!visible(document.getElementById('errorMessage')));
    callE.resolve(await parser.real(callE.file));
    await untilResult(window);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.deepEqual(page.errors, []);
});

test('"convert another" clears the source line along with the rest of the result', async () => {
    const { window, document } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe metni'), REVISION_1));
    await window.app.handleConvert();
    assert.notEqual(sourceLines(document)[0], '');

    document.getElementById('convertAnother').click();
    assertEmptyUploadState(document);
    assert.deepEqual(sourceLines(document), ['', '', '']);
    for (const id of ['resultSourceFile', 'resultConverted', 'resultOutput']) {
        assert.equal(document.getElementById(id).dataset.i18n, undefined, `${id} is not re-filled on a language change`);
    }
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(sourceLines(document), ['', '', '']);
});

test('the replace button is a keyboard-reachable button named in TR and EN', async () => {
    const { document, strings } = await loadPage({ app: true });
    const button = document.getElementById('replaceSource');
    assert.equal(button.localName, 'button');
    assert.equal(button.getAttribute('type'), 'button');
    assert.ok(!button.hasAttribute('tabindex') && !button.disabled && !button.hasAttribute('aria-hidden'));
    assert.ok(document.getElementById('downloadSection').contains(button));
    assert.ok(strings.tr['download.replace'] && strings.en['download.replace']);
    assert.notEqual(strings.tr['download.replace'], strings.en['download.replace']);
    assert.equal(button.textContent, strings.tr['download.replace']);
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(button.textContent, strings.en['download.replace']);
    assert.equal(document.getElementById('replaceInput').getAttribute('aria-label'), strings.en['download.replaceInputLabel']);
});

/** Each conversion note's code, list label and listed lines */
function noteLines(document) {
    return [...document.querySelectorAll('#conversionNotesList li.conversion-note')].map(item => ({
        code: item.dataset.code,
        label: item.querySelector('.conversion-note-examples-label')?.textContent ?? null,
        lines: [...item.querySelectorAll('.conversion-note-examples > li')].map(li => li.textContent)
    }));
}

test('located findings list one line per place in TR and EN, follow the toggle, skip document-wide places and show document text as text', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const parser = stubParser(page);
    const markup = '<img src=x onerror=alert(1)>';
    const findings = [
        { code: 'headersFooters', count: 1, examples: [], occurrences: [{ example: '', location: { kind: 'document' } }] },
        { code: 'hiddenText', count: 6, examples: ['Gizli', markup], occurrences: [
            { example: 'Gizli', location: { kind: 'paragraph', paragraph: 12, heading: 'AÇIKLAMALAR' } },
            { example: markup, location: { kind: 'cell', table: 2, row: 3, cell: 1, heading: markup } },
            { example: '', location: { kind: 'paragraph', paragraph: 3 } },
            { example: 'Üstte', location: { kind: 'header' } },
            { example: 'Altta', location: { kind: 'footer' } }
        ] },
        { code: 'symbols', count: 2, examples: ['Wingdings F0FC → ✓'], occurrences: [
            { example: 'Wingdings F0FC → ✓', location: { kind: 'paragraph', paragraph: 7, note: { kind: 'footnote' } } },
            { example: 'Wingdings F0FC → ✓', location: { kind: 'cell', table: 1, row: 1, cell: 2, heading: 'DELİLLER', note: { kind: 'endnote' } } }
        ] },
        { code: 'endnotesMoved', count: 1, examples: ['Son not'], occurrences: [{ example: 'Son not', location: { kind: 'document' } }] },
        // A finding from before locations existed still lists its examples
        { code: 'tabStops', count: 1, examples: ['Çubuk'] }
    ];
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    call.resolve(await parsedWith(parser, call, findings));
    await conversion;

    const expected = {
        tr: [
            { code: 'headersFooters', label: null, lines: [] },
            { code: 'hiddenText', label: 'Nerede:', lines: [
                'Paragraf 12 · “AÇIKLAMALAR” başlığı altında · “Gizli”',
                `Tablo 2, satır 3, hücre 1 · “${markup}” başlığı altında · “${markup}”`,
                'Paragraf 3',
                'Üst bilgi · “Üstte”',
                'Alt bilgi · “Altta”'
            ] },
            { code: 'symbols', label: 'Nerede:', lines: [
                'Dipnot · Paragraf 7 · Wingdings F0FC → ✓',
                'Son not · Tablo 1, satır 1, hücre 2 · “DELİLLER” başlığı altında · Wingdings F0FC → ✓'
            ] },
            { code: 'endnotesMoved', label: 'Örnekler:', lines: ['“Son not”'] },
            { code: 'tabStops', label: 'Örnekler:', lines: ['“Çubuk”'] }
        ],
        en: [
            { code: 'headersFooters', label: null, lines: [] },
            { code: 'hiddenText', label: 'Where:', lines: [
                'Paragraph 12 · under “AÇIKLAMALAR” · “Gizli”',
                `Table 2, row 3, cell 1 · under “${markup}” · “${markup}”`,
                'Paragraph 3',
                'Header · “Üstte”',
                'Footer · “Altta”'
            ] },
            { code: 'symbols', label: 'Where:', lines: [
                'Footnote · Paragraph 7 · Wingdings F0FC → ✓',
                'Endnote · Table 1, row 1, cell 2 · under “DELİLLER” · Wingdings F0FC → ✓'
            ] },
            { code: 'endnotesMoved', label: 'Examples:', lines: ['“Son not”'] },
            { code: 'tabStops', label: 'Examples:', lines: ['“Çubuk”'] }
        ]
    };
    const help = document.getElementById('conversionNotesHelp');
    assert.deepEqual(noteLines(document), expected.tr);
    assert.ok(visible(help));
    assert.equal(help.textContent, strings.tr['notes.locationHelp']);
    // The count still says when there are more places than are listed
    assert.equal(document.querySelector('[data-code="hiddenText"] .conversion-note-count').textContent, 'Sayı: 6');
    // Headings and examples are document text: shown as text, never parsed as markup
    assert.equal(document.querySelectorAll('#conversionNotes img').length, 0);

    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(noteLines(document), expected.en);
    assert.equal(help.textContent, strings.en['notes.locationHelp']);
    assert.equal(document.querySelectorAll('#conversionNotes img').length, 0);
    document.querySelector('[data-set-lang="tr"]').click();
    assert.deepEqual(noteLines(document), expected.tr);
});

test('the paragraph-number help shows only when a location line is listed, and goes with the notes', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const help = document.getElementById('conversionNotesHelp');
    assert.ok(!visible(help));

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    let conversion = window.app.handleConvert();
    let call = await parser.called(1);
    call.resolve(await parsedWith(parser, call, [
        { code: 'comments', count: 2, examples: [], occurrences: [{ example: '', location: { kind: 'document' } }] }
    ]));
    await conversion;
    assert.ok(visible(document.getElementById('conversionNotes')));
    assert.ok(!visible(help), 'no location line, no help');

    document.getElementById('convertAnother').click();
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    conversion = window.app.handleConvert();
    call = await parser.called(2);
    call.resolve(await parsedWith(parser, call, [
        { code: 'lineSpacing', count: 1, examples: ['Tam'], occurrences: [{ example: 'Tam', location: { kind: 'paragraph', paragraph: 4 } }] }
    ]));
    await conversion;
    assert.ok(visible(help));

    document.getElementById('convertAnother').click();
    assert.ok(!visible(document.getElementById('conversionNotes')));
    assert.ok(!visible(help));
});

// ---------- The receipt: the notes saved as a .txt, or printed ----------

const nodeCrypto = require('node:crypto');
const sha256 = bytes => nodeCrypto.createHash('sha256').update(bytes).digest('hex');

/** Give the jsdom page Node's Web Crypto, as a browser in a secure context has it */
function withWebCrypto(window) {
    Object.defineProperty(window, 'crypto', { configurable: true, value: nodeCrypto.webcrypto });
}

/** A captured receipt download: its file name, raw bytes, and lines without the BOM and \r\n */
async function receiptOf(download) {
    const bytes = Buffer.from(await download.blob.arrayBuffer());
    const text = bytes.toString('utf8');
    return { filename: download.filename, type: download.blob.type, bytes, text, lines: text.slice(1, -2).split('\r\n') };
}

test('the save-notes and print buttons are keyboard-reachable buttons named in TR and EN', async () => {
    const { document, strings } = await loadPage({ app: true });
    for (const [id, key] of [['saveNotesBtn', 'download.saveNotes'], ['printNotesBtn', 'download.print']]) {
        const button = document.getElementById(id);
        assert.equal(button.localName, 'button');
        assert.equal(button.getAttribute('type'), 'button');
        assert.ok(!button.hasAttribute('tabindex') && !button.disabled, `${id} is in the tab order`);
        assert.ok(document.getElementById('downloadSection').contains(button), `${id} is part of the result`);
        assert.equal(button.textContent, strings.tr[key]);
        document.querySelector('[data-set-lang="en"]').click();
        assert.equal(button.textContent, strings.en[key]);
        document.querySelector('[data-set-lang="tr"]').click();
    }
});

test('save-notes downloads a .txt receipt whose hashes match the .docx and the .udf, in the page language', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings, run } = page;
    withWebCrypto(window);
    run(`Date.now = () => ${CONVERTED_AT}`);
    const downloads = captureDownloads(page);
    const docx = await buildDocx('<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Gizli</w:t></w:r><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>');

    window.app.processFile(fileOf('Dilekçe Taslağı.docx', docx, REVISION_1));
    await window.app.handleConvert();
    document.getElementById('downloadBtn').click();
    document.getElementById('saveNotesBtn').click();
    assert.equal(downloads.length, 2);
    const udfBytes = Buffer.from(await downloads[0].blob.arrayBuffer());
    const receipt = await receiptOf(downloads[1]);

    assert.equal(receipt.filename, 'Dilekçe Taslağı-donusum-notlari.txt');
    assert.equal(receipt.type, 'text/plain;charset=utf-8');
    assert.deepEqual([...receipt.bytes.subarray(0, 3)], [0xef, 0xbb, 0xbf], 'starts with a UTF-8 byte order mark');
    assert.ok(receipt.text.endsWith('\r\n'));
    assert.doesNotMatch(receipt.text.replace(/\r\n/g, ''), /[\r\n]/, 'every line ends with \\r\\n');
    assert.deepEqual(receipt.lines.slice(0, 11), [
        strings.tr['receipt.title'],
        strings.tr['receipt.notVerified'],
        '',
        document.getElementById('resultSourceFile').textContent,
        `Kaynak SHA-256: ${sha256(docx)}`,
        'UDF dosyası: Dilekçe Taslağı.udf',
        `UDF SHA-256: ${sha256(udfBytes)}`,
        `Dönüştürüldü: ${moment('dateTime', CONVERTED_AT, 'tr')}`,
        '',
        strings.tr['notes.title'],
        strings.tr['notes.locationHelp']
    ]);
    assert.ok(receipt.lines.includes(`* ${strings.tr['notes.hiddenText']}`));
    assert.ok(receipt.lines.includes('  - Paragraf 1 · “Gizli”'));

    // The language toggle after converting changes the next receipt, and its name, and back
    document.querySelector('[data-set-lang="en"]').click();
    document.getElementById('saveNotesBtn').click();
    const english = await receiptOf(downloads[2]);
    assert.equal(english.filename, 'Dilekçe Taslağı-conversion-notes.txt');
    assert.equal(english.lines[0], strings.en['receipt.title']);
    assert.equal(english.lines[1], strings.en['receipt.notVerified']);
    assert.equal(english.lines[4], `Source SHA-256: ${sha256(docx)}`);
    assert.equal(english.lines[6], `UDF SHA-256: ${sha256(udfBytes)}`);
    assert.ok(english.lines.includes('  - Paragraph 1 · “Gizli”'));
    document.querySelector('[data-set-lang="tr"]').click();
    document.getElementById('saveNotesBtn').click();
    assert.equal((await receiptOf(downloads[3])).filename, 'Dilekçe Taslağı-donusum-notlari.txt');

    // The printed lines carry the same fingerprints and the full conversion date
    assert.equal(document.getElementById('resultSourceHash').textContent, `Kaynak SHA-256: ${sha256(docx)}`);
    assert.equal(document.getElementById('resultOutputHash').textContent, `UDF SHA-256: ${sha256(udfBytes)}`);
    assert.ok(visible(document.getElementById('resultSourceHash')) && visible(document.getElementById('resultOutputHash')));
    assert.equal(document.getElementById('resultConvertedAt').textContent, `Dönüştürüldü: ${moment('dateTime', CONVERTED_AT, 'tr')}`);
    assert.ok(!visible(document.getElementById('receiptNoNotes')), 'the result has notes');
    assert.deepEqual(page.errors, []);
});

test('the receipt lists every note line the page shows, in the same order', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const parser = stubParser(page);
    const downloads = captureDownloads(page);
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    const conversion = window.app.handleConvert();
    const call = await parser.called(1);
    call.resolve(await parsedWith(parser, call, [
        { code: 'pageDecorations', count: 1, examples: [] },
        { code: 'lineSpacing', count: 3, examples: ['Tam'], occurrences: [
            { example: 'Tam', location: { kind: 'paragraph', paragraph: 4, heading: 'OLAYLAR' } },
            { example: 'En az', location: { kind: 'cell', table: 1, row: 2, cell: 3 } }
        ] },
        { code: 'symbols', count: 1, examples: ['Wingdings F0FC → ✓'], occurrences: [
            { example: 'Wingdings F0FC → ✓', location: { kind: 'paragraph', paragraph: 2, note: { kind: 'endnote' } } }
        ] },
        { code: 'tabStops', count: 1, examples: ['Çubuk'] }
    ]));
    await conversion;

    for (const lang of ['tr', 'en']) {
        document.querySelector(`[data-set-lang="${lang}"]`).click();
        document.getElementById('saveNotesBtn').click();
        const { lines } = await receiptOf(downloads.at(-1));
        // What the page lists, flattened in reading order, the way the receipt writes it
        const screen = [];
        for (const group of document.querySelectorAll('.conversion-notes-tier')) {
            const heading = group.querySelector('.conversion-notes-tier-title').textContent;
            screen.push(heading, '-'.repeat(heading.length));
            for (const item of group.querySelectorAll('li.conversion-note')) {
                screen.push(`* ${item.querySelector('.conversion-note-text').textContent}`);
                const count = item.querySelector('.conversion-note-count');
                if (count) screen.push(`  ${count.textContent}`);
                const label = item.querySelector('.conversion-note-examples-label');
                if (label) screen.push(`  ${label.textContent}`);
                for (const li of item.querySelectorAll('.conversion-note-examples > li')) screen.push(`  - ${li.textContent}`);
            }
        }
        assert.deepEqual(lines.slice(lines.indexOf(document.getElementById('conversionNotesTitle').textContent) + 2).filter(line => line !== ''), screen);
        assert.deepEqual(screen.filter(line => line.startsWith('* ')).length, 4);
    }
});

test('a conversion with no notes saves a receipt that says so, and the printed copy says so too', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    withWebCrypto(window);
    const downloads = captureDownloads(page);
    const docx = await docxWith('Temiz dilekçe');
    window.app.processFile(fileOf('temiz.docx', docx));
    await window.app.handleConvert();
    assert.ok(!visible(document.getElementById('conversionNotes')));
    assert.ok(visible(document.getElementById('receiptNoNotes')));
    assert.equal(document.getElementById('receiptNoNotes').textContent, strings.tr['receipt.noNotes']);

    document.getElementById('saveNotesBtn').click();
    const { lines } = await receiptOf(downloads[0]);
    assert.equal(lines[1], strings.tr['receipt.notVerified']);
    assert.match(lines[3], /^Kaynak: temiz\.docx \([\d.]+(?:,\d+)? KB\)$/);
    assert.equal(lines[4], `Kaynak SHA-256: ${sha256(docx)}`);
    assert.deepEqual(lines.slice(-2), [strings.tr['notes.title'], strings.tr['receipt.noNotes']]);
});

test('without crypto.subtle the receipt is still saved, with no hash lines', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    Object.defineProperty(window, 'crypto', { configurable: true, value: {} });
    const downloads = captureDownloads(page);
    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    await window.app.handleConvert();
    assert.ok(visible(document.getElementById('downloadSection')));

    document.getElementById('saveNotesBtn').click();
    const { lines } = await receiptOf(downloads[0]);
    assert.equal(lines[1], strings.tr['receipt.notVerified']);
    assert.ok(!lines.some(line => line.includes('SHA-256')));
    assert.equal(lines[4], 'UDF dosyası: dilekce.udf');
    assert.ok(!visible(document.getElementById('resultSourceHash')));
    assert.ok(!visible(document.getElementById('resultOutputHash')));
    assert.deepEqual(page.errors, []);
});

test('the print button prints the result; with no result neither button does anything', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    let printed = 0;
    window.print = () => { printed++; };
    const downloads = captureDownloads(page);

    document.getElementById('printNotesBtn').click();
    document.getElementById('saveNotesBtn').click();
    assert.equal(printed, 0);
    assert.equal(downloads.length, 0);

    window.app.processFile(fileOf('dilekce.docx', await docxWith('Dilekçe')));
    await window.app.handleConvert();
    document.getElementById('printNotesBtn').click();
    assert.equal(printed, 1);
    assert.deepEqual(page.errors, []);
});

test('replacing the source or converting another drops the old receipt and its hashes', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    withWebCrypto(window);
    const parser = stubParser(page);
    const downloads = captureDownloads(page);
    const oldDocx = await docxWith('Dilekçe eski sürüm');
    const newDocx = await docxWith('Dilekçe yeni sürüm');

    window.app.processFile(fileOf('dilekce.docx', oldDocx, REVISION_1));
    const first = window.app.handleConvert();
    const call1 = await parser.called(1);
    call1.resolve(await parsedWith(parser, call1, [{ code: 'comments', count: 1, examples: [] }]));
    await first;
    assert.ok(window.app.receipt);

    pickReplacement(window, document, fileOf('dilekce.docx', newDocx, REVISION_2));
    const call2 = await parser.called(2);
    assert.equal(window.app.receipt, null, 'the old receipt goes at once');
    assert.equal(document.getElementById('resultSourceHash').textContent, '');
    assert.ok(!visible(document.getElementById('resultSourceHash')));
    window.app.handleSaveNotes();
    assert.equal(downloads.length, 0, 'nothing to save while the new revision converts');

    call2.resolve(await parsedWith(parser, call2, []));
    await untilResult(window);
    document.getElementById('saveNotesBtn').click();
    const { lines } = await receiptOf(downloads[0]);
    assert.equal(lines[4], `Kaynak SHA-256: ${sha256(newDocx)}`);
    assert.ok(lines[3].includes(moment('dateTime', REVISION_2, 'tr')));
    assert.ok(!lines.some(line => line.includes(sha256(oldDocx))));
    assert.ok(!lines.some(line => line.includes(page.strings.tr['notes.comments'])), 'the old notes are gone');

    document.getElementById('convertAnother').click();
    assert.equal(window.app.receipt, null);
    assert.ok(!visible(document.getElementById('receiptNoNotes')));
    window.app.handleSaveNotes();
    assert.equal(downloads.length, 1);
});

test('a run made stale while it hashes never sets the receipt or its hashes', async () => {
    const page = await loadPage({ app: true });
    const { window, document, run } = page;
    // Hold the hashing until the test lets it finish
    window.__hashes = [];
    run('sha256Hex = data => new Promise(resolve => window.__hashes.push(() => resolve("f".repeat(64))))');

    window.app.processFile(fileOf('a.docx', await docxWith('Dilekçe A')));
    const conversion = window.app.handleConvert();
    while (window.__hashes.length < 2) await settle();
    document.getElementById('removeFile').click();
    for (const finish of window.__hashes) finish();
    await conversion;
    await settle();

    assert.equal(window.app.receipt, null);
    assert.equal(window.app.convertedBlob, null);
    assert.equal(document.getElementById('resultSourceHash').textContent, '');
    assert.ok(!visible(document.getElementById('downloadSection')));
});

// A paragraph with a tab stop of its own (TabSet), which the converter reports nothing about
const TAB_STOP_PARAGRAPH = '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="2268"/></w:tabs></w:pPr>' +
    '<w:r><w:t>Davacı</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Ali Veli</w:t></w:r></w:p>';
const HIDDEN_TEXT_PARAGRAPH = '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Gizli</w:t></w:r><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>';

/** Wait until the app shows a result (a replacement converts without handing back its promise) */
async function untilResult(window) {
    for (let i = 0; i < 500 && !window.app.receipt; i++) await settle();
    assert.ok(window.app.receipt, 'the conversion finished');
}

/** The checks listed for the UYAP editor, as [check id, text] pairs */
const listedChecks = document => [...document.querySelectorAll('#editorChecksList > li.editor-check')]
    .map(item => [item.dataset.check, item.querySelector('.conversion-note-text').textContent]);

test('the UYAP editor checks are a labelled region, in no live region', async () => {
    const { document, strings } = await loadPage({ app: true });
    const checks = document.getElementById('editorChecks');
    assert.equal(checks.getAttribute('role'), 'region');
    assert.equal(checks.getAttribute('aria-labelledby'), 'editorChecksTitle');
    assert.equal(document.getElementById('editorChecksTitle').textContent, strings.tr['checks.title']);
    assert.ok(!visible(checks), 'hidden before any result');
    for (let el = checks; el; el = el.parentElement) {
        assert.ok(!['status', 'alert', 'log'].includes(el.getAttribute('role')), `${el.id || el.localName} has no live role`);
        assert.ok(!el.hasAttribute('aria-live'), `${el.id || el.localName} has no aria-live`);
    }
});

test('a conversion with no notes but a tab stop shows the checks alone, translated, and saves them in the receipt', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const downloads = captureDownloads(page);
    window.app.processFile(fileOf('sekmeli.docx', await buildDocx(TAB_STOP_PARAGRAPH)));
    await window.app.handleConvert();

    assert.ok(!visible(document.getElementById('conversionNotes')), 'no notes');
    assert.ok(visible(document.getElementById('editorChecks')));
    assert.deepEqual(listedChecks(document), [['tabStops', strings.tr['checks.tabStops']]]);
    assert.equal(document.querySelectorAll('#editorChecksList .conversion-note-count').length, 0, 'one paragraph: no count');
    // The checks the page shows are the ones the receipt carries, from the .udf just made
    assert.deepEqual(JSON.parse(JSON.stringify(window.app.receipt.checks)), [{ id: 'tabStops', key: 'checks.tabStops', count: null }]);
    assert.match(await udfText(window.app.convertedBlob), /TabSet="/);

    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(listedChecks(document), [['tabStops', strings.en['checks.tabStops']]]);
    assert.equal(document.getElementById('editorChecksTitle').textContent, strings.en['checks.title']);
    document.getElementById('saveNotesBtn').click();
    const { lines } = await receiptOf(downloads[0]);
    assert.deepEqual(lines.slice(-6), [strings.en['receipt.noNotes'], '', strings.en['checks.title'], strings.en['checks.help'],
        '', `* ${strings.en['checks.tabStops']}`]);
    document.querySelector('[data-set-lang="tr"]').click();

    document.getElementById('convertAnother').click();
    assert.ok(!visible(document.getElementById('editorChecks')));
    assert.equal(document.querySelectorAll('#editorChecksList *').length, 0);
    assert.deepEqual(page.errors, []);
});

test('with notes the checks follow them; a plain document shows neither; replacing or removing the file clears them', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const downloads = captureDownloads(page);
    window.app.processFile(fileOf('dilekce.docx', await buildDocx(HIDDEN_TEXT_PARAGRAPH + TAB_STOP_PARAGRAPH + TAB_STOP_PARAGRAPH)));
    await window.app.handleConvert();

    const notes = document.getElementById('conversionNotes');
    const checks = document.getElementById('editorChecks');
    assert.ok(visible(notes) && visible(checks));
    assert.ok(notes.compareDocumentPosition(checks) & window.Node.DOCUMENT_POSITION_FOLLOWING, 'the checks come after the notes');
    assert.deepEqual(listedChecks(document), [['tabStops', strings.tr['checks.tabStops']]]);
    assert.equal(document.querySelector('#editorChecksList .conversion-note-count').textContent, 'Sayı: 2');

    // The receipt: the notes, then the checks, the way the page lists them
    document.getElementById('saveNotesBtn').click();
    const { lines } = await receiptOf(downloads[0]);
    const notesAt = lines.indexOf(strings.tr['notes.title']);
    const checksAt = lines.indexOf(strings.tr['checks.title']);
    assert.ok(notesAt > 0 && checksAt > notesAt && lines.indexOf(`* ${strings.tr['notes.hiddenText']}`) < checksAt);
    assert.deepEqual(lines.slice(checksAt), [strings.tr['checks.title'], strings.tr['checks.help'], '', `* ${strings.tr['checks.tabStops']}`, '  Sayı: 2']);

    // Replacing the source drops them at once; a plain revision shows neither notes nor checks
    pickReplacement(window, document, fileOf('dilekce.docx', await docxWith('Düz metin')));
    assert.ok(!visible(checks), 'gone as soon as the replacement starts');
    assert.equal(document.querySelectorAll('#editorChecksList *').length, 0);
    await untilResult(window);
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.ok(!visible(notes) && !visible(checks));
    assert.deepEqual(JSON.parse(JSON.stringify(window.app.receipt.checks)), []);

    // Removing the file after a result with checks clears them too
    pickReplacement(window, document, fileOf('dilekce.docx', await buildDocx(TAB_STOP_PARAGRAPH)));
    await untilResult(window);
    assert.ok(visible(checks));
    document.getElementById('convertAnother').click();
    assert.ok(!visible(checks));
    assert.equal(document.querySelectorAll('#editorChecksList *').length, 0);
    assert.deepEqual(page.errors, []);
});

/** A file whose reads the browser refuses, as once it was saved again after it was chosen */
function changedFile(name, bytes) {
    const refuse = async () => { throw Object.assign(new Error('could not be read'), { name: 'NotReadableError' }); };
    return { name, size: bytes.length, arrayBuffer: refuse, slice: () => ({ arrayBuffer: refuse }) };
}

test('a file that changed after it was chosen is said to have changed, not to be invalid, also as a new source', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const docx = await docxWith('Dilekçe metni');
    const shown = () => visible(document.getElementById('errorMessage')) && document.getElementById('errorText').textContent;
    const createParser = window.app.createParser;
    for (const name of ['dilekce.pdf', 'dilekce.docx']) {
        // The PDF reader itself doesn't load here
        window.app.createParser = name.endsWith('.pdf') ? () => ({ parse: file => file.arrayBuffer() }) : createParser;
        window.app.processFile(changedFile(name, docx));
        await window.app.handleConvert();
        assert.equal(shown(), strings.tr['error.fileChanged'], name);
        assert.equal(document.activeElement, document.getElementById('convertBtn'));
    }
    window.app.processFile(fileOf('dilekce.docx', docx));
    await window.app.handleConvert();
    assert.equal(shown(), false);
    await window.app.replaceSource(changedFile('dilekce.docx', docx));
    assert.equal(shown(), strings.tr['error.fileChanged']);
    assert.ok(!visible(document.getElementById('downloadSection')));

    // A file that can be read keeps the message for what is wrong with it
    const readable = Object.assign(changedFile('bozuk.docx', docx), { slice: () => ({ arrayBuffer: async () => new ArrayBuffer(1) }) });
    window.app.processFile(readable);
    await window.app.handleConvert();
    assert.equal(shown(), strings.tr['error.parse']);
});

/** Drag over an element, then drop there; what a real drag carries, and whether the page took it over */
function dragOnto(window, element, { files = [], types = ['Files'] } = {}) {
    const events = ['dragover', 'drop'].map(type => {
        const event = new window.Event(type, { bubbles: true, cancelable: true });
        event.dataTransfer = { files: type === 'drop' ? files : [], types, dropEffect: 'copy' };
        element.dispatchEvent(event);
        return event;
    });
    return events.map(event => [event.defaultPrevented, event.dataTransfer.dropEffect]);
}

test('a file dropped outside the drop areas is kept from the browser, and dragged text is left to it', async () => {
    const { window, document } = await loadPage({ app: true });
    const file = fileOf('a.docx', await docxWith('A'));
    for (const place of [document.body, document.querySelector('h1'), document.getElementById('mergeBtn')]) {
        assert.deepEqual(dragOnto(window, place, { files: [file] }), [[true, 'none'], [true, 'none']]);
    }
    assert.equal(window.app.selectedFile, null);
    for (const place of [document.body, document.getElementById('uploadCard')]) {
        assert.deepEqual(dragOnto(window, place, { types: ['text/plain'] }), [[false, 'copy'], [false, 'copy']]);
    }
    // A link let go over the upload zone, as an attachment dragged out of a web mail, doesn't open in place of the page
    assert.deepEqual(dragOnto(window, document.getElementById('uploadZone'), { types: ['text/uri-list'] }), [[true, 'copy'], [true, 'copy']]);
    assert.equal(window.app.selectedFile, null);
});

test('the converter\'s card takes a dropped file beside a chosen one and a result, but not during a conversion', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const card = document.getElementById('uploadCard');
    const [a, b, c, d] = await Promise.all(['a', 'b', 'c', 'd'].map(async name => fileOf(`${name}.docx`, await docxWith(`Metin ${name}`))));
    const drop = (...files) => dragOnto(window, card, { files });
    const finished = async () => { while (!visible(document.getElementById('downloadSection'))) await settle(); };

    window.app.processFile(a);
    drop(b);
    assert.equal(document.getElementById('fileName').textContent, 'b.docx');
    assert.ok(!card.classList.contains('drag-over'));

    // During the conversion it stays with its file
    const conversion = window.app.handleConvert();
    assert.deepEqual(drop(c), [[true, 'none'], [true, 'none']]);
    await conversion;
    assert.equal(window.app.receipt.source.name, 'b.docx');

    // On a result, a refused file leaves it; one file is converted in its place; of several, the first is only chosen
    drop(fileOf('notlar.txt', 'metin'));
    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.invalidType']);
    assert.equal(window.app.receipt.source.name, 'b.docx');
    drop(c);
    assert.ok(!visible(document.getElementById('downloadSection')));
    await finished();
    assert.equal(window.app.receipt.source.name, 'c.docx');
    assert.ok(!visible(document.getElementById('errorMessage')));
    drop(d, a);
    assert.ok(!visible(document.getElementById('downloadSection')));
    assert.equal(window.app.selectedFile, d);
    assert.equal(document.getElementById('fileNote').textContent, strings.tr['file.onlyOne'].replace('{name}', 'd.docx'));
    assert.ok(visible(document.getElementById('convertBtn')) && !document.getElementById('convertBtn').disabled);
    assert.equal(document.activeElement, document.getElementById('convertBtn'));
});
