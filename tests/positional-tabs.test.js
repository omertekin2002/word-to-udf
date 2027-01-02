const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');
const { loadPage } = require('./helpers/page');

// Word's positional tab (w:ptab, ECMA-376 Part 1, 17.3.3.23), which Header & Footer › Insert
// Alignment Tab and the built-in Blank (Three Columns) header and footer write, aligns the text
// after it left, centred or right at a point Word computes from the margins or the paragraph's
// indents, ignoring the paragraph's tab stops. Where that point can be computed, the paragraph's
// TabSet is exactly those stops; elsewhere the tab is written as before and reported (positionalTabs).

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const BREAK = '<w:r><w:br/></w:r>';
const ptab = (alignment, relativeTo = 'margin', leader = 'none') =>
    `<w:r><w:ptab w:relativeTo="${relativeTo}" w:alignment="${alignment}" w:leader="${leader}"/></w:r>`;
const tabs = (...stops) => `<w:tabs>${stops.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos}"/>`).join('')}</w:tabs>`;
const paragraphStyle = (id, pPr) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:pPr>${pPr}</w:pPr></w:style>`;
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:pict><v:shape style="width:200pt;height:50pt"><v:textbox><w:txbxContent>' +
    `${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;

// A4 with 1417-twip (2.5 cm) margins: 453.6 pt of text. With 1701-twip margins: 425.2 pt. A stop at the
// text's right edge is written about a point before it, at 452.5 or 424.5, so that text ending there fits.
const pageWith = margin => `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="${margin}" w:bottom="1417" w:left="${margin}" w:header="708" w:footer="708" w:gutter="0"/>`;
const A4_1417 = pageWith(1417);
const HEADER_REFERENCE = '<w:headerReference w:type="default" r:id="rIdHeader1"/>';
const FOOTER_REFERENCE = '<w:footerReference w:type="default" r:id="rIdFooter1"/>';
const headerPart = inner => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner });
const footerPart = inner => ({ name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner });
// Word's built-in Header style: a centre stop at 4536 twips and a right stop at 9072 (A4 with 2.5 cm margins)
const HEADER_STYLE = paragraphStyle('Header', tabs(['center', 4536], ['right', 9072]));

// The letterhead line the issue reproduces
const LETTERHEAD = r('Av. Örnek Hukuk Bürosu') + ptab('center') + r('Dilekçe') + ptab('right') + r('Sayfa');

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const occurrences = (parsed, code) => (plain(parsed.findings).find(f => f.code === code) || { occurrences: [] }).occurrences;
const codes = parsed => plain(parsed.findings).map(f => f.code);

/** The TabSet attribute of the one UDF paragraph holding exactly this text (null when absent) */
function tabSetOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0].closest('paragraph').getAttribute('TabSet');
}

/** Left stops without a leader at each multiple of interval (points) from first up to last */
function defaultStops(interval, first, last) {
    const stops = [];
    for (let k = first; k <= last; k++) stops.push(`${(Math.round(k * interval * 10) / 10).toFixed(1)}:0:0`);
    return stops.join(',');
}

test('the letterhead in a header with no style stops is centred and right-aligned at the margins, with no note', async () => {
    const result = await convertBody(p(r('Metin')), {
        sectPr: HEADER_REFERENCE + A4_1417,
        parts: [headerPart(p(LETTERHEAD))]
    });

    // 453.6 / 2 = 226.8; no default stops (36, 72, …) that a tab would reach first
    assert.equal(tabSetOf(result, 'Av. Örnek Hukuk Bürosu'), '226.8:1:0,452.5:2:0');
    assert.ok(result.content.includes('Av. Örnek Hukuk Bürosu\tDilekçe\tSayfa'));
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('with Word\'s Header style and 3 cm margins, the right stop is at the margin, not the style\'s 453.6', async () => {
    const result = await convertBody(p(r('Metin')), {
        sectPr: HEADER_REFERENCE + pageWith(1701),
        parts: [headerPart(p(LETTERHEAD, '<w:pStyle w:val="Header"/>'))],
        styles: HEADER_STYLE
    });

    // 595.3 - 2 × 85.05 = 425.2 pt of text
    assert.equal(tabSetOf(result, 'Av. Örnek Hukuk Bürosu'), '212.6:1:0,424.5:2:0');
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('the same paragraph in the footer, the body and a footnote gets the same stops', async () => {
    const line = name => r(name) + ptab('center') + r(`${name} orta`) + ptab('right') + r(`${name} sağ`);
    const result = await convertBody(
        p(line('Gövde')) + p(r('Atıf') + footnoteRef(1)), {
            sectPr: FOOTER_REFERENCE + A4_1417,
            parts: [footerPart(p(line('Alt')))],
            footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' ') + line('Dipnot')) }
        });

    for (const text of ['Gövde', 'Alt', 'Dipnot']) assert.equal(tabSetOf(result, text), '226.8:1:0,452.5:2:0', text);
    assert.deepEqual(findingSummaries(result.parsed.findings).filter(f => ['positionalTabs', 'tabStops'].includes(f.code)), []);
});

test('the paragraph\'s own, inherited and implied stops are replaced, not merged', async () => {
    const result = await convertBody(
        p(r('Kendi') + ptab('right') + r('sağ'), tabs(['left', 1985], ['center', 4000])) +
        p(r('Asılı') + ptab('center') + r('orta'), '<w:ind w:left="708" w:hanging="708"/>') +
        p(r('Stilli') + ptab('center') + r('orta'), '<w:pStyle w:val="Header"/>'),
        { sectPr: A4_1417, styles: HEADER_STYLE });

    assert.equal(tabSetOf(result, 'Kendi'), '452.5:2:0');
    assert.equal(tabSetOf(result, 'Asılı'), '226.8:1:0');
    assert.equal(tabSetOf(result, 'Stilli'), '226.8:1:0');
});

test('relativeTo="indent" measures between the paragraph\'s written indents', async () => {
    const result = await convertBody(
        p(r('Girintili') + ptab('center', 'indent') + r('orta') + ptab('right', 'indent') + r('sağ'),
            '<w:ind w:left="720" w:right="1440"/>') +
        p(r('Karışık') + ptab('center', 'indent') + r('orta') + ptab('right', 'margin') + r('sağ'),
            '<w:ind w:left="720" w:right="1440"/>') +
        // An indent into the margin is written at the margin, and measured there
        p(r('Kenarda') + ptab('right', 'indent') + r('sağ'), '<w:ind w:right="-567"/>'),
        { sectPr: A4_1417 });

    // From 36 to 453.6 - 72 = 381.6: the centre is 208.8
    assert.equal(tabSetOf(result, 'Girintili'), '208.8:1:0,380.5:2:0');
    // The right stop is past the right indent, which would wrap its text: this one line is written without it
    assert.equal(tabSetOf(result, 'Karışık'), '208.8:1:0,452.5:2:0');
    assert.deepEqual([...result.doc.querySelectorAll('elements paragraph')].map(el => el.getAttribute('RightIndent')), ['72.0', '0.0', '0.0']);
    assert.equal(tabSetOf(result, 'Kenarda'), '452.5:2:0');
    assert.deepEqual(codes(result.parsed), ['marginIndents']);
});

test('a dot, hyphen or middle-dot leader is kept as the w:tab leaders are; an underscore leader is dashed with the tabStops note', async () => {
    const result = await convertBody(
        p(r('Noktalı') + ptab('right', 'margin', 'dot') + r('1')) +
        p(r('Tireli') + ptab('right', 'margin', 'hyphen') + r('2')) +
        p(r('Orta nokta') + ptab('right', 'margin', 'middleDot') + r('3')) +
        p(r('Alt çizgi') + ptab('right', 'margin', 'underscore') + r('4')),
        { sectPr: A4_1417 });

    assert.equal(tabSetOf(result, 'Noktalı'), '452.5:2:1');
    assert.equal(tabSetOf(result, 'Tireli'), '452.5:2:2');
    assert.equal(tabSetOf(result, 'Orta nokta'), '452.5:2:1');
    assert.equal(tabSetOf(result, 'Alt çizgi'), '452.5:2:2');
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'tabStops', count: 1, examples: ['Alt çizgi4'] }]);
});

test('positional tabs in a table cell or a text box keep today\'s output and are reported as positionalTabs', async () => {
    const line = name => r(name) + ptab('center') + r('orta') + ptab('right') + r('sağ');
    const result = await convertBody(
        tbl(p(line('Hücrede'))) +
        p(r('Çapa') + textBox(p(line('Kutuda')))),
        { sectPr: A4_1417 });

    // Word's default stops, every 36 pt, as for a plain tab (see tests/tabs.test.js)
    for (const text of ['Hücrede', 'Kutuda']) assert.equal(tabSetOf(result, text), defaultStops(36, 1, 12), text);
    assert.deepEqual(occurrences(result.parsed, 'positionalTabs'), [
        { example: 'Hücredeortasağ', location: { kind: 'cell', table: 1, row: 1, cell: 1 } },
        { example: 'Kutudaortasağ', location: { kind: 'paragraph', paragraph: 1 } }
    ]);
});

test('a paragraph mixing w:tab and w:ptab, or with positions that don\'t increase, is written as today and reported once', async () => {
    const result = await convertBody(
        p(r('Karışık') + TAB + r('düz') + ptab('right') + r('sağ')) +
        p(r('Geri') + ptab('right') + r('sağ') + ptab('center') + r('orta')) +
        p(r('Soldan') + ptab('left') + r('sol')) +
        p(r('Sağdan') + ptab('right') + r('sağ'), '<w:ind w:left="9072"/>') +
        p(r('Düz') + TAB + r('x')),
        { sectPr: A4_1417 });

    // Sağdan's line starts at the right margin, where its tab would align
    for (const text of ['Karışık', 'Geri', 'Soldan', 'Sağdan', 'Düz']) assert.equal(tabSetOf(result, text), defaultStops(36, 1, 12), text);
    assert.deepEqual(findingSummaries(result.parsed.findings).filter(f => f.code === 'positionalTabs'), [
        { code: 'positionalTabs', count: 4, examples: ['Karışıkdüzsağ', 'Gerisağorta', 'Soldansol'] }
    ]);
    assert.deepEqual(occurrences(result.parsed, 'positionalTabs').map(o => o.location.paragraph), [1, 2, 3, 4]);
});

test('each line of a paragraph reaches the stops in order; a line that would skip one is reported', async () => {
    const line = name => r(name) + ptab('center') + r('orta') + ptab('right') + r('sağ');
    const result = await convertBody(
        p(line('İki satır') + BREAK + line('ikinci')) +
        p(line('Ön ek') + BREAK + r('Kısa') + ptab('center') + r('orta')) +
        p(line('Atlayan') + BREAK + r('Sağa') + ptab('right') + r('sağ')),
        { sectPr: A4_1417 });

    assert.equal(tabSetOf(result, 'İki satır'), '226.8:1:0,452.5:2:0');
    assert.equal(tabSetOf(result, 'Ön ek'), '226.8:1:0,452.5:2:0');
    // A tab on the second line would reach the centre stop first
    assert.equal(tabSetOf(result, 'Atlayan'), defaultStops(36, 1, 12));
    assert.deepEqual(occurrences(result.parsed, 'positionalTabs').map(o => o.example), ['AtlayanortasağSağasağ']);
});

test('a paragraph joined to the next by a hidden mark places the joined positional tabs with its own layout', async () => {
    const hiddenMark = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';
    const result = await convertBody(
        p(r('Başlık: '), '<w:ind w:left="720"/>' + hiddenMark) +
        p(r('metin') + ptab('center', 'indent') + r('orta'), '<w:ind w:left="2880"/>'),
        { sectPr: A4_1417 });

    // The first paragraph's indent: from 36 to 453.6, centred at 244.8
    assert.equal(tabSetOf(result, 'Başlık: '), '244.8:1:0');
    assert.deepEqual(codes(result.parsed), ['joinedParagraphs']);
});

test('a missing or unknown alignment or relativeTo is reported, not guessed', async () => {
    const result = await convertBody(
        p(r('Hizasız') + '<w:r><w:ptab w:relativeTo="margin" w:leader="none"/></w:r>' + r('x')) +
        p(r('Bilinmeyen') + '<w:r><w:ptab w:relativeTo="page" w:alignment="right"/></w:r>' + r('x')),
        { sectPr: A4_1417 });

    for (const text of ['Hizasız', 'Bilinmeyen']) assert.equal(tabSetOf(result, text), defaultStops(36, 1, 12), text);
    assert.equal(plain(result.parsed.findings).find(f => f.code === 'positionalTabs').count, 2);
});

test('a positional tab in a footnote table is reported with the note\'s layout findings', async () => {
    const result = await convertBody(p(r('Atıf') + footnoteRef(1)), {
        sectPr: A4_1417,
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Not')) + tbl(p(r('Tabloda') + ptab('right') + r('sağ'))) }
    });

    assert.equal(tabSetOf(result, 'Tabloda'), defaultStops(36, 1, 12));
    assert.deepEqual(occurrences(result.parsed, 'positionalTabs'),
        [{ example: 'Tablodasağ', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }]);
});

test('the note is listed with the layout notes, on the page and in the saved receipt, in both languages', async () => {
    const { parsed } = await convertBody(p(r('Hücre değil') + TAB + r('x') + ptab('right') + r('sağ')));
    const findings = plain(parsed.findings);
    assert.deepEqual(findings.map(f => f.code), ['positionalTabs']);

    for (const lang of ['tr', 'en']) {
        const { window, document, strings, run } = await loadPage({ app: true, url: `https://word-to-udf.test/?lang=${lang}` });
        assert.equal(window.app.showNotes(findings), 1);
        const group = document.querySelector('#conversionNotesList > .conversion-notes-tier');
        assert.equal(group.dataset.tier, 'layout');
        assert.equal(group.querySelector('li.conversion-note').dataset.code, 'positionalTabs');

        const receipt = run('buildReceipt')({ source: { name: 'dilekce.docx', size: '1 KB', lastModified: 0, output: 'dilekce.udf' },
            convertedAt: 0, sourceHash: null, outputHash: null, findings });
        const lines = receipt.slice(1, -2).split('\r\n');
        const at = lines.indexOf(strings[lang]['notes.tierLayout']);
        assert.ok(at > 0, lines.join('\n'));
        assert.ok(lines.indexOf(`* ${strings[lang]['notes.positionalTabs']}`) > at, lines.join('\n'));
    }
});
