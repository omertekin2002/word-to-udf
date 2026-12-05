const { test } = require('node:test');
const assert = require('node:assert/strict');
const { webcrypto } = require('node:crypto');
const { loadPage } = require('./helpers/page');

const MOMENT_OPTIONS = {
    dateTime: { year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }
};
const dateTime = (ms, lang) => new Intl.DateTimeFormat(lang, MOMENT_OPTIONS.dateTime).format(ms);

// Midday UTC, so these are 21 November in any time zone within ±11 hours
const MODIFIED = Date.UTC(2026, 10, 21, 12, 3, 9);
const CONVERTED_AT = Date.UTC(2026, 10, 21, 12, 45, 2);
const SOURCE_HASH = 'a'.repeat(64);
const OUTPUT_HASH = 'b'.repeat(64);

const SOURCE = { name: 'dilekçe taslağı.docx', size: '12.3 KB', lastModified: MODIFIED, output: 'dilekçe taslağı.udf' };

// Findings of every tier, given out of tier order: a formatting note, a content note with places
// (a cell under a heading, a footnote, a document-wide place that lists nothing), a layout note with
// examples only, a content note with neither, and a code the page has no message for
const FINDINGS = [
    { code: 'subscript', count: 1, examples: ['2'] },
    { code: 'hiddenText', count: 4, examples: ['Gizli'], occurrences: [
        { example: 'Gizli', location: { kind: 'cell', table: 2, row: 3, cell: 1, heading: 'DELİLLER' } },
        { example: 'Not metni', location: { kind: 'paragraph', paragraph: 7, note: { kind: 'footnote' } } },
        { example: '', location: { kind: 'document' } }
    ] },
    { code: 'tabStops', count: 2, examples: ['Çubuk'] },
    { code: 'comments', count: 1, examples: [] },
    { code: 'notAFinding', count: 1, examples: ['x'] }
];

/** The receipt's lines, without its byte order mark and \r\n endings */
function receiptLines(text) {
    assert.equal(text[0], '\uFEFF', 'starts with a UTF-8 byte order mark');
    assert.ok(text.endsWith('\r\n'));
    assert.doesNotMatch(text.replace(/\r\n/g, ''), /[\r\n]/, 'every line ends with \\r\\n');
    return text.slice(1, -2).split('\r\n');
}

async function receiptPage(lang = 'tr') {
    const page = await loadPage({ app: true, url: `https://word-to-udf.test/?lang=${lang}` });
    return { ...page, build: receipt => page.run('buildReceipt')(receipt) };
}

test('the receipt lists the source, the hashes and the ranked notes, in Turkish', async () => {
    const { build, strings } = await receiptPage('tr');
    const lines = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: SOURCE_HASH, outputHash: OUTPUT_HASH, findings: FINDINGS }));
    assert.deepEqual(lines, [
        'WORD TO UDF: DÖNÜŞÜM NOTLARI',
        strings.tr['receipt.notVerified'],
        '',
        `Kaynak: dilekçe taslağı.docx (12.3 KB, değiştirilme ${dateTime(MODIFIED, 'tr')})`,
        `Kaynak SHA-256: ${SOURCE_HASH}`,
        'UDF dosyası: dilekçe taslağı.udf',
        `UDF SHA-256: ${OUTPUT_HASH}`,
        `Dönüştürüldü: ${dateTime(CONVERTED_AT, 'tr')}`,
        '',
        'Bu dönüşümle ilgili notlar',
        strings.tr['notes.locationHelp'],
        '',
        'İçerik değişti ya da atlandı',
        '----------------------------',
        '',
        `* ${strings.tr['notes.hiddenText']}`,
        '  Sayı: 4',
        '  Nerede:',
        '  - Tablo 2, satır 3, hücre 1 · “DELİLLER” başlığı altında · “Gizli”',
        '  - Dipnot · Paragraf 7 · “Not metni”',
        '',
        `* ${strings.tr['notes.comments']}`,
        '',
        'Yapı ve düzen değişti',
        '---------------------',
        '',
        `* ${strings.tr['notes.tabStops']}`,
        '  Sayı: 2',
        '  Örnekler:',
        '  - “Çubuk”',
        '',
        'Biçim yaklaşık olarak korundu',
        '-----------------------------',
        '',
        `* ${strings.tr['notes.subscript']}`,
        '  Örnekler:',
        '  - “2”'
    ]);
    assert.match(lines[1], /UYAP Doküman Editörü’nde kontrol edilmedi/);
});

test('the receipt is written in English when the page is', async () => {
    const { build, strings } = await receiptPage('en');
    const lines = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: SOURCE_HASH, outputHash: OUTPUT_HASH, findings: FINDINGS }));
    assert.deepEqual(lines.slice(0, 13), [
        'WORD TO UDF: CONVERSION NOTES',
        strings.en['receipt.notVerified'],
        '',
        `Source: dilekçe taslağı.docx (12.3 KB, modified ${dateTime(MODIFIED, 'en')})`,
        `Source SHA-256: ${SOURCE_HASH}`,
        'UDF file: dilekçe taslağı.udf',
        `UDF SHA-256: ${OUTPUT_HASH}`,
        `Converted: ${dateTime(CONVERTED_AT, 'en')}`,
        '',
        'Notes on this conversion',
        strings.en['notes.locationHelp'],
        '',
        'Content omitted or changed'
    ]);
    assert.match(lines[1], /not been checked in the UYAP Document Editor/);
    assert.ok(lines.includes('  - Table 2, row 3, cell 1 · under “DELİLLER” · “Gizli”'));
    assert.ok(lines.includes('  - Footnote · Paragraph 7 · “Not metni”'));
    assert.ok(lines.includes('Formatting approximated'));
    assert.ok(lines.includes('  Examples:'));
});

test('a receipt with no notes still names the source and says it has not been checked', async () => {
    const { build, strings } = await receiptPage('tr');
    const undated = { ...SOURCE, lastModified: null };
    for (const findings of [[], [{ code: 'notAFinding', count: 1, examples: [] }]]) {
        const lines = receiptLines(build({ source: undated, convertedAt: CONVERTED_AT, sourceHash: SOURCE_HASH, outputHash: OUTPUT_HASH, findings }));
        assert.deepEqual(lines, [
            'WORD TO UDF: DÖNÜŞÜM NOTLARI',
            strings.tr['receipt.notVerified'],
            '',
            'Kaynak: dilekçe taslağı.docx (12.3 KB)',
            `Kaynak SHA-256: ${SOURCE_HASH}`,
            'UDF dosyası: dilekçe taslağı.udf',
            `UDF SHA-256: ${OUTPUT_HASH}`,
            `Dönüştürüldü: ${dateTime(CONVERTED_AT, 'tr')}`,
            '',
            'Bu dönüşümle ilgili notlar',
            strings.tr['receipt.noNotes']
        ]);
    }
});

test('without hashes the receipt leaves the hash lines out', async () => {
    const { build } = await receiptPage('en');
    const lines = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: [] }));
    assert.ok(!lines.some(line => line.includes('SHA-256')));
    assert.deepEqual(lines.slice(3, 6), [
        `Source: dilekçe taslağı.docx (12.3 KB, modified ${dateTime(MODIFIED, 'en')})`,
        'UDF file: dilekçe taslağı.udf',
        `Converted: ${dateTime(CONVERTED_AT, 'en')}`
    ]);
});

test('a line break in document text is written as a space, as the page shows it', async () => {
    const { build } = await receiptPage('tr');
    const text = build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: [
        { code: 'hiddenText', count: 1, examples: [], occurrences: [
            { example: 'iki\nsatır', location: { kind: 'paragraph', paragraph: 2, heading: 'A\r\nB' } }
        ] }
    ] });
    assert.ok(receiptLines(text).includes('  - Paragraf 2 · “A B” başlığı altında · “iki satır”'));
});

test('the receipt file name follows the page language and keeps the source name as toUdfFilename does', async () => {
    const page = await loadPage({ app: true });
    const name = file => page.run('receiptFilename')(file);
    assert.equal(name('Dilekçe Taslağı İŞ.docx'), 'Dilekçe Taslağı İŞ-donusum-notlari.txt');
    assert.equal(name('ARA KARAR.DOCX'), 'ARA KARAR-donusum-notlari.txt');
    assert.equal(name('.docx'), 'document-donusum-notlari.txt');
    assert.equal(page.run('toUdfFilename')('Dilekçe Taslağı İŞ.docx'), 'Dilekçe Taslağı İŞ.udf');
    page.document.querySelector('[data-set-lang="en"]').click();
    assert.equal(name('Dilekçe Taslağı İŞ.docx'), 'Dilekçe Taslağı İŞ-conversion-notes.txt');
});

test('sha256Hex hashes bytes and blobs, and gives null without crypto.subtle', async () => {
    const page = await loadPage({ app: true });
    const { window, run } = page;
    const sha256Hex = run('sha256Hex');
    const original = Object.getOwnPropertyDescriptor(window, 'crypto');
    Object.defineProperty(window, 'crypto', { configurable: true, value: webcrypto });
    // SHA-256 of "abc" (FIPS 180-2, appendix B.1)
    const abc = 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad';
    assert.equal(await sha256Hex(Buffer.from('abc')), abc);
    assert.equal(await sha256Hex(new window.Blob(['abc'])), abc);

    for (const value of [{}, undefined]) {
        Object.defineProperty(window, 'crypto', { configurable: true, value });
        assert.equal(await sha256Hex(Buffer.from('abc')), null);
    }
    if (original) Object.defineProperty(window, 'crypto', original);
});

const CHECKS = [
    { id: 'tabStops', key: 'checks.tabStops', count: 3 },
    { id: 'tableLayout', key: 'checks.tableLayout', count: null }
];

test('the receipt lists what to check in the UYAP editor after the notes, under its own heading', async () => {
    for (const lang of ['tr', 'en']) {
        const { build, strings } = await receiptPage(lang);
        const s = strings[lang];
        const withNotes = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: FINDINGS, checks: CHECKS }));
        const without = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: FINDINGS }));
        const checkLines = ['', s['checks.title'], s['checks.help'], '', `* ${s['checks.tabStops']}`,
            `  ${lang === 'tr' ? 'Sayı' : 'Count'}: 3`, '', `* ${s['checks.tableLayout']}`];
        assert.deepEqual(withNotes, [...without, ...checkLines], lang);
        assert.equal(withNotes[1], s['receipt.notVerified'], 'the "not checked in the UYAP editor" line is unchanged');

        // With no notes the checks still follow the "no notes" line
        const clean = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: [], checks: CHECKS }));
        assert.deepEqual(clean.slice(clean.indexOf(s['receipt.noNotes']) + 1), checkLines);
    }
});

test('with no checks the receipt has no checks heading', async () => {
    const { build, strings } = await receiptPage('tr');
    for (const checks of [[], undefined]) {
        const lines = receiptLines(build({ source: SOURCE, convertedAt: CONVERTED_AT, sourceHash: null, outputHash: null, findings: [], checks }));
        assert.ok(!lines.includes(strings.tr['checks.title']));
        assert.equal(lines.at(-1), strings.tr['receipt.noNotes']);
    }
});
