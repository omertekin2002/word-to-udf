const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { buildDocx, compoundFile, declareSize } = require('./helpers');
const { PAGE_URL, loadPage, fileOf, visible } = require('./helpers/page');

const ROOT = path.resolve(__dirname, '..');
const HTML = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');

const normalize = text => text.replace(/\s+/g, ' ').trim();

/**
 * Assert every translated piece of the page shows `lang`'s string
 */
function assertPageIn(document, dictionary, lang) {
    assert.equal(document.documentElement.lang, lang);
    assert.equal(document.title, dictionary['meta.title']);
    for (const el of document.querySelectorAll('[data-i18n]')) {
        assert.equal(el.textContent, fill(dictionary[el.dataset.i18n], el, lang), `[data-i18n="${el.dataset.i18n}"]`);
    }
    for (const el of document.querySelectorAll('[data-i18n-html]')) {
        assert.equal(el.innerHTML, dictionary[el.dataset.i18nHtml], `[data-i18n-html="${el.dataset.i18nHtml}"]`);
    }
    for (const el of document.querySelectorAll('[data-i18n-attr]')) {
        for (const [attr, key] of attrPairs(el)) {
            assert.equal(el.getAttribute(attr), dictionary[key], `${attr} of [data-i18n-attr] ${key}`);
        }
    }
}

// How a moment param is written: {dateTime: ms} as date and time, {time: ms} as the time of day; {fileSize: bytes} is a size
const MOMENT_FORMATS = {
    dateTime: { year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' },
    time: { hour: '2-digit', minute: '2-digit', second: '2-digit' }
};

function formatValue(value, lang) {
    if (value !== null && typeof value === 'object') {
        // The page counts in units of 1024, and none of these files is a megabyte or under a kilobyte
        if (typeof value.fileSize === 'number') return `${(value.fileSize / 1024).toLocaleString(lang, { maximumFractionDigits: 2 })} KB`;
        for (const [style, options] of Object.entries(MOMENT_FORMATS)) {
            if (typeof value[style] === 'number') return new Intl.DateTimeFormat(lang, options).format(value[style]);
        }
    }
    return String(value);
}

// A dictionary string with an element's data-i18n-params filled in, in `lang`
function fill(text, el, lang) {
    const params = el.dataset.i18nParams ? JSON.parse(el.dataset.i18nParams) : {};
    return text.replace(/\{(\w+)\}/g, (match, name) => (name in params ? formatValue(params[name], lang) : match));
}

function attrPairs(el) {
    return el.dataset.i18nAttr.split(';').map(pair => pair.split(':').map(part => part.trim()));
}

function pressed(document) {
    return Object.fromEntries([...document.querySelectorAll('[data-set-lang]')]
        .map(button => [button.dataset.setLang, button.getAttribute('aria-pressed')]));
}

const STORAGE_KEY = 'word-to-udf.lang';

test('the tr and en dictionaries have the same keys', async () => {
    const { strings } = await loadPage();
    assert.deepEqual(Object.keys(strings).sort(), ['en', 'tr']);
    assert.deepEqual(Object.keys(strings.en).sort(), Object.keys(strings.tr).sort());
    for (const lang of ['tr', 'en']) {
        for (const [key, value] of Object.entries(strings[lang])) {
            assert.ok(typeof value === 'string' && value.trim() !== '', `${lang}.${key} is empty`);
        }
    }
});

test('every key used by index.html and app.js exists in both dictionaries', async () => {
    const { strings } = await loadPage();
    const { document } = new JSDOM(HTML).window;
    const keys = new Set(['meta.title']);
    for (const el of document.querySelectorAll('[data-i18n]')) keys.add(el.dataset.i18n);
    for (const el of document.querySelectorAll('[data-i18n-html]')) keys.add(el.dataset.i18nHtml);
    for (const el of document.querySelectorAll('[data-i18n-attr]')) {
        for (const [attr, key] of attrPairs(el)) {
            assert.ok(attr && key, `malformed data-i18n-attr "${el.dataset.i18nAttr}"`);
            keys.add(key);
        }
    }
    const appSource = ['js/app.js', 'js/receipt.js', 'js/editor-checks.js', 'js/merge-app.js'].map(file => fs.readFileSync(path.join(ROOT, file), 'utf8')).join('\n');
    const appKeys = [...appSource.matchAll(/'((?:error|progress|notes|result|receipt|checks|merge)\.[\w.]+)'/g)].map(match => match[1]);
    assert.ok(appKeys.length >= 13, 'app.js message keys found');
    for (const key of appKeys) keys.add(key);

    for (const key of keys) {
        assert.ok(key in strings.tr, `missing tr key ${key}`);
        assert.ok(key in strings.en, `missing en key ${key}`);
    }
});

test('the static markup is the Turkish text, so the page reads correctly before scripts run', async () => {
    const { strings } = await loadPage();
    const { document } = new JSDOM(HTML).window;
    assert.equal(document.documentElement.lang, 'tr');
    assert.equal(document.title, strings.tr['meta.title']);
    for (const el of document.querySelectorAll('[data-i18n]')) {
        assert.equal(normalize(el.textContent), strings.tr[el.dataset.i18n], `[data-i18n="${el.dataset.i18n}"]`);
    }
    for (const el of document.querySelectorAll('[data-i18n-html]')) {
        assert.equal(normalize(el.innerHTML), strings.tr[el.dataset.i18nHtml]);
    }
    for (const el of document.querySelectorAll('[data-i18n-attr]')) {
        for (const [attr, key] of attrPairs(el)) assert.equal(el.getAttribute(attr), strings.tr[key]);
    }
});

test('a first visit is in Turkish, even though the browser is English', async () => {
    const { window, document, strings } = await loadPage();
    assert.match(window.navigator.language, /^en/);
    assertPageIn(document, strings.tr, 'tr');
    assert.deepEqual(pressed(document), { tr: 'true', en: 'false' });
    assert.equal(window.localStorage.getItem(STORAGE_KEY), null, 'nothing saved until the user chooses');
});

test('the EN button switches the page to English without a reload, and TR switches back', async () => {
    const { window, document, strings } = await loadPage();
    const before = window.document;

    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(window.document, before);
    assertPageIn(document, strings.en, 'en');
    assert.deepEqual(pressed(document), { tr: 'false', en: 'true' });
    assert.equal(window.localStorage.getItem(STORAGE_KEY), 'en');

    document.querySelector('[data-set-lang="tr"]').click();
    assertPageIn(document, strings.tr, 'tr');
    assert.deepEqual(pressed(document), { tr: 'true', en: 'false' });
    assert.equal(window.localStorage.getItem(STORAGE_KEY), 'tr');
});

test('the toggle is a pair of real buttons in a labelled group', async () => {
    const { document } = await loadPage();
    const group = document.querySelector('.lang-toggle');
    assert.equal(group.getAttribute('role'), 'group');
    assert.equal(group.getAttribute('aria-label'), 'Dil');
    const buttons = [...group.querySelectorAll('[data-set-lang]')];
    assert.deepEqual(buttons.map(b => b.textContent), ['TR', 'EN']);
    for (const button of buttons) {
        assert.equal(button.tagName, 'BUTTON');
        assert.equal(button.type, 'button');
        assert.ok(button.getAttribute('aria-label'));
    }
});

test('a saved choice persists across reloads', async () => {
    const first = await loadPage();
    first.document.querySelector('[data-set-lang="en"]').click();
    const saved = first.window.localStorage.getItem(STORAGE_KEY);

    const reloaded = await loadPage({ storage: { [STORAGE_KEY]: saved } });
    assertPageIn(reloaded.document, reloaded.strings.en, 'en');
    assert.deepEqual(pressed(reloaded.document), { tr: 'false', en: 'true' });
});

test('?lang= overrides the saved choice', async () => {
    const en = await loadPage({ url: `${PAGE_URL}?lang=en`, storage: { [STORAGE_KEY]: 'tr' } });
    assertPageIn(en.document, en.strings.en, 'en');

    const tr = await loadPage({ url: `${PAGE_URL}?lang=tr`, storage: { [STORAGE_KEY]: 'en' } });
    assertPageIn(tr.document, tr.strings.tr, 'tr');
});

test('an unknown ?lang= or saved value falls back to Turkish', async () => {
    const page = await loadPage({ url: `${PAGE_URL}?lang=de`, storage: { [STORAGE_KEY]: 'fr' } });
    assertPageIn(page.document, page.strings.tr, 'tr');
});

test('switching language with ?lang= in the URL keeps the URL in step', async () => {
    const { window, document } = await loadPage({ url: `${PAGE_URL}?lang=tr` });
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(new URL(window.location.href).searchParams.get('lang'), 'en');
});

test('t() falls back to the key and fills {placeholders}', async () => {
    const { run } = await loadPage();
    assert.equal(run("t('no.such.key')"), 'no.such.key');
    run("I18N_STRINGS.tr['test.greeting'] = 'Merhaba {name}'");
    assert.equal(run("t('test.greeting', { name: 'Dünya' })"), 'Merhaba Dünya');
});

test('t() writes {dateTime: ms} and {time: ms} params in the active language', async () => {
    const { run } = await loadPage();
    // Midday UTC, so the date is 21 November in any time zone within ±11 hours
    const moment = Date.UTC(2026, 10, 21, 12, 3, 9);
    run("I18N_STRINGS.tr['test.when'] = I18N_STRINGS.en['test.when'] = '{at}|{clock}'");
    const shown = () => run(`t('test.when', { at: { dateTime: ${moment} }, clock: { time: ${moment} } })`);
    for (const lang of ['tr', 'en']) {
        run(`applyLanguage('${lang}')`);
        assert.equal(shown(), formatValue({ dateTime: moment }, lang) + '|' + formatValue({ time: moment }, lang), lang);
    }
    run("applyLanguage('tr')");
    assert.match(shown(), /^21\.11\.2026 \d\d:\d\d:09\|\d\d:\d\d:09$/);
    run("applyLanguage('en')");
    assert.match(shown(), /^11\/21\/2026, \d\d:\d\d:09 [AP]M\|\d\d:\d\d:09 [AP]M$/);
});

test('a non-.docx file gets a translated error, which follows a language change', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    window.app.processFile(fileOf('notes.txt', 'plain text'));

    const errorText = document.getElementById('errorText');
    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(errorText.textContent, strings.tr['error.invalidType']);

    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(errorText.textContent, strings.en['error.invalidType']);
});

// Files that aren't a .docx or .pdf, refused by their name, and the message each gets
const REFUSED_BY_NAME = [
    ['dilekce.doc', 'error.legacyDoc'],
    ['dilekce.docm', 'error.otherWordFormat'],
    ['sablon.dotx', 'error.otherWordFormat'],
    ['sablon.dotm', 'error.otherWordFormat'],
    ['sablon.dot', 'error.otherWordFormat'],
    ['dilekce.odt', 'error.otherTextFormat'],
    ['dilekce.rtf', 'error.otherTextFormat'],
    ['dilekce.udf', 'error.alreadyUdf']
];

for (const [name, key] of REFUSED_BY_NAME) {
    test(`${name} gets ${key}, which follows a language change`, async () => {
        const { window, document, strings } = await loadPage({ app: true });
        window.app.processFile(fileOf(name, 'not read'));

        const errorText = document.getElementById('errorText');
        assert.ok(visible(document.getElementById('errorMessage')));
        assert.equal(errorText.textContent, strings.tr[key]);

        document.querySelector('[data-set-lang="en"]').click();
        assert.equal(errorText.textContent, strings.en[key]);
        document.querySelector('[data-set-lang="tr"]').click();
        assert.equal(errorText.textContent, strings.tr[key]);
    });
}

test('a real Word 97–2003 file under its own .doc name gets error.legacyDoc, as it does renamed to .docx', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.doc', await compoundFile(['WordDocument', '1Table'])));

    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.legacyDoc']);
    assert.equal(window.app.selectedFile, null, 'refused before it is selected or read');
});

test('a corrupt .docx gets a translated error and the raw error still goes to the console', async () => {
    const { window, document, strings, errors } = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    window.app.processFile(fileOf('broken.docx', 'this is not a zip archive'));
    await window.app.handleConvert();

    assert.ok(visible(document.getElementById('errorMessage')));
    assert.equal(document.getElementById('errorText').textContent, strings.en['error.parse']);
    assert.ok(errors.some(args => args.some(arg => arg instanceof Error || /parse|zip/i.test(String(arg)))),
        'the underlying error is logged');

    document.querySelector('[data-set-lang="tr"]').click();
    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.parse']);
});

// A .docx whose word/document.xml stops mid-paragraph
async function truncatedDocx() {
    const zip = await JSZip.loadAsync(await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>'));
    const documentXml = await zip.file('word/document.xml').async('string');
    zip.file('word/document.xml', documentXml.slice(0, documentXml.indexOf('</w:t>')));
    return zip.generateAsync({ type: 'nodebuffer' });
}

// A .docx whose word/document.xml declares it decompresses to 200 MiB, past the per-part limit
async function oversizedDocx() {
    return declareSize(await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>'), 'word/document.xml', 200 * 1024 * 1024);
}

// A .docx whose body is only a chunk embedded by another program (w:altChunk) and empty paragraphs
async function embeddedOnlyDocx() {
    return buildDocx('<w:p/><w:altChunk r:id="rId_afchunk"/>', { chunks: { 'afchunk.mht': 'MIME-Version: 1.0\r\n\r\n<p>Dilekçe</p>' } });
}

const NAMED_FAILURES = [
    ['a damaged .docx', 'error.corrupt', truncatedDocx],
    ['a password-protected .docx', 'error.encrypted', async () => compoundFile(['EncryptionInfo', 'EncryptedPackage'])],
    ['a .doc renamed to .docx', 'error.legacyDoc', async () => compoundFile(['WordDocument', '1Table'])],
    ['a .docx too large to convert', 'error.tooLarge', oversizedDocx],
    ['a .docx whose only content is embedded by another program', 'error.embeddedOnly', embeddedOnlyDocx]
];

for (const [what, key, build] of NAMED_FAILURES) {
    test(`${what} gets ${key} in the page language and no download`, async () => {
        const { window, document, strings } = await loadPage({ app: true });
        window.app.processFile(fileOf('dilekce.docx', await build()));
        await window.app.handleConvert();

        const errorText = document.getElementById('errorText');
        assert.ok(visible(document.getElementById('errorMessage')));
        assert.ok(!visible(document.getElementById('downloadSection')));
        assert.equal(window.app.convertedBlob, null);
        assert.equal(errorText.textContent, strings.tr[key]);

        document.querySelector('[data-set-lang="en"]').click();
        assert.equal(errorText.textContent, strings.en[key]);
    });
}

test('a .docx whose UDF would be too large gets error.tooLarge, not the general message', async () => {
    const { window, document, strings, run } = await loadPage({ app: true });
    run('UdfGenerator.prototype.generate = async () => { throw outputTooLarge(); }');
    window.app.processFile(fileOf('dilekce.docx', await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>')));
    await window.app.handleConvert();
    assert.ok(!visible(document.getElementById('downloadSection')));
    assert.equal(document.getElementById('errorText').textContent, strings.tr['error.tooLarge']);
});

test('an upper-case .DOCX name downloads as .udf', async () => {
    const { window } = await loadPage({ app: true });
    window.app.processFile(fileOf('DILEKCE.DOCX', 'not converted here'));

    assert.equal(window.app.outputFilename, 'DILEKCE.udf');
});

for (const lang of ['tr', 'en']) {
    test(`a .docx converts end to end with the page in ${lang}`, async () => {
        const { window, document, strings } = await loadPage({ url: `${PAGE_URL}?lang=${lang}`, app: true });
        const docx = await buildDocx('<w:p><w:r><w:t>Dilekçe metni</w:t></w:r></w:p>');
        window.app.processFile(fileOf('dilekce.docx', docx));
        await window.app.handleConvert();

        assert.ok(!visible(document.getElementById('errorMessage')), document.getElementById('errorText').textContent);
        assert.ok(visible(document.getElementById('downloadSection')));
        assert.equal(window.app.outputFilename, 'dilekce.udf');
        assert.equal(document.getElementById('progressText').textContent, strings[lang]['progress.complete']);
        assertPageIn(document, strings[lang], lang);

        const udf = await JSZip.loadAsync(await window.app.convertedBlob.arrayBuffer());
        assert.match(await udf.file('content.xml').async('string'), /Dilekçe metni/);
    });
}

test('every finding code the parsers report has a TR and an EN message, and app.js maps it', async () => {
    const { strings, run } = await loadPage({ app: true });
    const codes = run('FINDING_CODES');
    assert.deepEqual([...codes], ['damagedParts', 'headersFooters', 'pageNumbers', 'headerFooterOnEveryPage', 'comments', 'hiddenText', 'coveredText', 'clippedText', 'sameColorText', 'doubtfulText', 'tinyText', 'nestedTables', 'missingImage', 'unsupportedImage',
        'damagedImage', 'croppedImages', 'rotatedImages', 'pictureEffects', 'unconvertedDrawing', 'groupedDrawings', 'shrunkImages', 'notesMoved', 'endnotesMoved', 'noteNumbering', 'noteRestarts', 'noteTables', 'lineSpacing', 'tabStops', 'positionalTabs', 'marginIndents', 'rightToLeft', 'symbols', 'tableBorders',
        'tablePlacement', 'tableWidth', 'tableStyleConditional', 'rowHeights', 'rowPageBreaks', 'cellLayout', 'tableShading', 'verticalText', 'equations', 'embeddedContent', 'trackedChanges',
        'sectionLayout', 'paperSize', 'pageDecorations', 'pageLayout', 'subscript', 'doubleStrikethrough', 'underlineStyles', 'listMarkers', 'listNumbersAsText', 'listMarkerFormatting', 'paragraphBorders', 'paragraphShading', 'paragraphBoxes',
        'textFrames', 'textBoxes', 'floatingImages', 'dropCaps', 'joinedParagraphs', 'characterSpacing', 'characterBorders', 'textEffects', 'hyperlinks', 'formFields',
        'placeholderText', 'mergeFields', 'fieldResults', 'fieldNumbering', 'emptyFields', 'boundControls', 'underlinedTabs', 'phoneticGuides', 'unrecognizedContent']);
    const keys = run('FINDING_KEYS');
    const pdfCodes = run('PDF_FINDING_CODES');
    assert.ok([...pdfCodes].every(code => code.startsWith('pdf')), 'told apart from the .docx codes');
    assert.deepEqual(Object.keys(keys).sort(), [...codes, ...pdfCodes].sort());
    for (const code of [...codes, ...pdfCodes]) {
        assert.equal(keys[code], `notes.${code}`);
        for (const lang of ['tr', 'en']) {
            assert.ok(strings[lang][`notes.${code}`], `${lang} message for ${code}`);
        }
    }
    for (const key of ['notes.title', 'notes.count', 'notes.examples', 'notes.where', 'notes.locationHelp']) {
        assert.ok(strings.tr[key] && strings.en[key], key);
    }
    assert.match(strings.tr['notes.count'], /\{count\}/);
    assert.match(strings.en['notes.count'], /\{count\}/);
});

// A document with a first-page header, two comments, a table nested past the depth limit whose text looks like
// markup, and a GIF picture
async function docxWithFindings() {
    const p = inner => `<w:p>${inner}</w:p>`;
    const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const tbl = cells => `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cells.map(c => `<w:tc>${c}</w:tc>`).join('')}</w:tr></w:tbl>`;
    const picture = '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic><pic:blipFill><a:blip r:embed="rId_image1"/></pic:blipFill></pic:pic>' +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const comment = (id, text) => `<w:comment w:id="${id}" w:author="Yazar">${p(r(text))}</w:comment>`;
    return buildDocx(p(r('Dilekçe metni')) + tbl([p(r('Dış')) + tbl([tbl([tbl([p(r('&lt;img src=x&gt; iç tablo'))])])])]) + p(picture), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        media: { 'image1.gif': Buffer.from('GIF89a', 'latin1') },
        parts: [
            { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Üst bilgi ') + `<w:fldSimple w:instr=" PAGE ">${r('1')}</w:fldSimple>`) },
            { name: 'comments.xml', root: 'comments', type: 'comments', id: 'rIdComments', inner: comment(0, 'Bir') + comment(1, 'İki') }
        ]
    });
}

/** A location line's text in a language: the dictionary strings named, filled in and joined by " · " */
function where(dictionary, ...parts) {
    return parts.map(part => (typeof part === 'string' ? part
        : Object.entries(part[1] || {}).reduce((text, [name, value]) => text.replace(`{${name}}`, value),
            dictionary[`notes.location.${part[0]}`]))).join(' · ');
}

function noteItems(document) {
    return [...document.querySelectorAll('#conversionNotesList li.conversion-note')].map(item => ({
        code: item.dataset.code,
        text: item.querySelector('.conversion-note-text').textContent,
        count: item.querySelector('.conversion-note-count')?.textContent ?? null,
        examples: [...item.querySelectorAll('.conversion-note-examples > li')].map(li => li.textContent)
    }));
}

test('a conversion with findings lists them under the download button, translated, and the list follows a language change', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    window.app.processFile(fileOf('dilekce.docx', await docxWithFindings()));
    await window.app.handleConvert();

    assert.ok(visible(document.getElementById('downloadSection')));
    const notes = document.getElementById('conversionNotes');
    assert.ok(visible(notes));
    assert.equal(notes.getAttribute('role'), 'region');
    assert.ok(notes.contains(document.getElementById('conversionNotesTitle')));

    // The header and comments are document-wide, so they list no place. The content notes come
    // first, so the unsupported picture is listed before the flattened table, whose layout changed
    const expected = lang => [
        { code: 'pageNumbers', text: strings[lang]['notes.pageNumbers'], count: null, examples: [] },
        { code: 'comments', text: strings[lang]['notes.comments'], count: strings[lang]['notes.count'].replace('{count}', '2'), examples: [] },
        { code: 'unsupportedImage', text: strings[lang]['notes.unsupportedImage'], count: null,
            examples: [where(strings[lang], ['paragraph', { paragraph: 2 }], 'GIF')] },
        { code: 'nestedTables', text: strings[lang]['notes.nestedTables'], count: null,
            examples: [where(strings[lang], ['cell', { table: 1, row: 1, cell: 1 }], '“<img src=x> iç tablo”')] }
    ];
    assert.deepEqual(noteItems(document), expected('tr'));
    assert.equal(document.getElementById('conversionNotesTitle').textContent, strings.tr['notes.title']);
    assertPageIn(document, strings.tr, 'tr');

    // Document text is shown as text, never parsed as markup
    assert.equal(document.querySelectorAll('#conversionNotes img').length, 0);

    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(noteItems(document), expected('en'));
    assert.equal(document.getElementById('conversionNotesTitle').textContent, 'Notes on this conversion');
    assertPageIn(document, strings.en, 'en');
});

test('a clean conversion keeps the notes hidden, and "Convert another file" clears them', async () => {
    const { window, document } = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    const notes = document.getElementById('conversionNotes');
    assert.ok(!visible(notes), 'hidden before any conversion');

    window.app.processFile(fileOf('dilekce.docx', await docxWithFindings()));
    await window.app.handleConvert();
    assert.ok(visible(notes));
    assert.equal(noteItems(document).length, 4);

    document.getElementById('convertAnother').click();
    assert.ok(!visible(notes));
    assert.equal(noteItems(document).length, 0);

    window.app.processFile(fileOf('temiz.docx', await buildDocx('<w:p><w:r><w:t>Temiz metin</w:t></w:r></w:p>')));
    await window.app.handleConvert();
    assert.ok(visible(document.getElementById('downloadSection')));
    assert.ok(!visible(notes));
    assert.equal(noteItems(document).length, 0);
});

test('hidden text, moved notes, lost line heights and lost tab stops are listed in both languages', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    const p = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
    const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const docx = await buildDocx(
        p(r('Birinci bölüm'), '<w:sectPr/>') +
        p(r('Görünen ') + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Gizli not</w:t></w:r>') +
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>') +
        p(r('Tam satır'), '<w:spacing w:line="360" w:lineRule="exact"/>') +
        p(r('Çubuk sekme'), '<w:tabs><w:tab w:val="bar" w:pos="720"/></w:tabs>'), {
            footnotes: { 1: p(r('Dipnot metni')) },
            endnotes: { 1: p(r('Son not metni')) },
            settings: '<w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr>'
        });
    window.app.processFile(fileOf('dilekce.docx', docx));
    await window.app.handleConvert();

    // Moved endnotes are a setting of the whole document, so their examples are listed without a place
    const expected = lang => [
        { code: 'hiddenText', text: strings[lang]['notes.hiddenText'], count: null,
            examples: [where(strings[lang], ['paragraph', { paragraph: 2 }], '“Gizli not”')] },
        { code: 'notesMoved', text: strings[lang]['notes.notesMoved'], count: null,
            examples: [where(strings[lang], ['footnote'], ['paragraph', { paragraph: 3 }], '“Dipnot metni”')] },
        { code: 'endnotesMoved', text: strings[lang]['notes.endnotesMoved'], count: null, examples: ['“Son not metni”'] },
        { code: 'lineSpacing', text: strings[lang]['notes.lineSpacing'], count: null,
            examples: [where(strings[lang], ['paragraph', { paragraph: 5 }], '“Tam satır”')] },
        { code: 'tabStops', text: strings[lang]['notes.tabStops'], count: null,
            examples: [where(strings[lang], ['paragraph', { paragraph: 6 }], '“Çubuk sekme”')] }
    ];
    const labels = lang => [strings[lang]['notes.where'], strings[lang]['notes.where'], strings[lang]['notes.examples'],
        strings[lang]['notes.where'], strings[lang]['notes.where']];
    const labelTexts = () => [...document.querySelectorAll('.conversion-note-examples-label')].map(label => label.textContent);
    assert.ok(visible(document.getElementById('conversionNotes')));
    assert.ok(visible(document.getElementById('conversionNotesHelp')), 'how paragraphs are counted');
    assert.deepEqual(noteItems(document), expected('tr'));
    assert.deepEqual(labelTexts(), labels('tr'));
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(noteItems(document), expected('en'));
    assert.deepEqual(labelTexts(), labels('en'));
    assert.equal(document.getElementById('conversionNotesHelp').textContent, strings.en['notes.locationHelp']);
    assert.notEqual(strings.tr['notes.tabStops'], strings.en['notes.tabStops']);
});

test('unaccepted tracked changes are listed in both languages, with their places', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    const rev = 'w:id="1" w:author="Avukat"';
    const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const deleted = text => `<w:del ${rev}><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
    const docx = await buildDocx(
        `<w:p>${r('Kabul ')}<w:ins ${rev}>${r('edilmemiş ekleme')}</w:ins></w:p>` +
        `<w:p><w:pPr><w:rPr><w:del ${rev}/></w:rPr></w:pPr>${deleted('Silinen paragraf')}</w:p>` +
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        `<w:tr><w:tc><w:p>${r('Kalan satır')}</w:p></w:tc></w:tr>` +
        `<w:tr><w:trPr><w:del ${rev}/></w:trPr><w:tc><w:p>${deleted('Silinen satır')}</w:p></w:tc></w:tr></w:tbl>`);
    window.app.processFile(fileOf('dilekce.docx', docx));
    await window.app.handleConvert();

    const expected = lang => [{
        code: 'trackedChanges', text: strings[lang]['notes.trackedChanges'], count: strings[lang]['notes.count'].replace('{count}', '3'),
        examples: [
            where(strings[lang], ['paragraph', { paragraph: 1 }], '“Kabul edilmemiş ekleme”'),
            where(strings[lang], ['paragraph', { paragraph: 2 }]),
            where(strings[lang], ['cell', { table: 1, row: 2, cell: 1 }])
        ]
    }];
    assert.ok(visible(document.getElementById('conversionNotes')));
    assert.deepEqual(noteItems(document), expected('tr'));
    assert.match(strings.tr['notes.trackedChanges'], /Gözden Geçir › Kabul Et/);
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(noteItems(document), expected('en'));
    assert.match(strings.en['notes.trackedChanges'], /Review › Accept/);
});

test('converted and left-out symbols are listed in both languages, with unquoted font and code examples', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    const sym = (font, char) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`;
    const docx = await buildDocx(`<w:p>${sym('Wingdings', 'F0FE')}<w:r><w:t xml:space="preserve"> Kabul </w:t></w:r>` +
        `${sym('Wingdings', 'F0A8')}<w:r><w:t xml:space="preserve"> Ret </w:t></w:r>${sym('Webdings', 'F021')}</w:p>`);
    window.app.processFile(fileOf('dilekce.docx', docx));
    await window.app.handleConvert();

    const expected = lang => [{
        code: 'symbols',
        text: strings[lang]['notes.symbols'],
        count: strings[lang]['notes.count'].replace('{count}', '3'),
        examples: ['Wingdings F0FE → ☑', 'Wingdings F0A8 → □', 'Webdings F021']
            .map(example => where(strings[lang], ['paragraph', { paragraph: 1 }], example))
    }];
    assert.ok(visible(document.getElementById('conversionNotes')));
    assert.deepEqual(noteItems(document), expected('tr'));
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(noteItems(document), expected('en'));
    assert.notEqual(strings.tr['notes.symbols'], strings.en['notes.symbols']);
});

test('the landing panels list what the converter keeps and what it doesn\'t yet, matching the README', async () => {
    const { strings } = await loadPage();
    const { document } = new JSDOM(HTML).window;
    const panel = title => [...document.querySelector(`.rail-title[data-i18n="${title}"]`).parentElement.querySelectorAll('.spec-list > li')]
        .map(li => li.dataset.i18n);
    assert.deepEqual(panel('converts.title'), ['converts.formatting', 'converts.tables', 'converts.lists', 'converts.notes', 'converts.images', 'converts.pdf']);
    assert.deepEqual(panel('notYet.title'), ['notYet.fields', 'notYet.comments', 'notYet.trackChanges', 'notYet.ocr', 'notYet.check']);
    for (const lang of ['tr', 'en']) {
        const notYet = panel('notYet.title').map(key => strings[lang][key]).join(' | ');
        // OLE previews are embedded (#69) and first-page headers are reported (#167): neither is "not yet"
        assert.doesNotMatch(notYet, /OLE|ilk sayfa|first-page/i, lang);
        assert.match(strings[lang]['converts.images'], /OLE/, lang);
        assert.match(strings[lang]['notYet.check'], /UYAP/, lang);
    }
});
