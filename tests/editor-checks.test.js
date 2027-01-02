/**
 * What to check in the UYAP editor (js/editor-checks.js): each check is listed exactly when the
 * content.xml the generator wrote has its construct, in a fixed order, at most once. The documents
 * go through the real parser and generator.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { loadConverter, convertBody } = require('./helpers');
const { loadPage } = require('./helpers/page');
const { petitions } = require('./fixtures/petitions');
const { UNDOCUMENTED_EXCEPTIONS, UNDOCUMENTED_VALUE_EXCEPTIONS } = require('./helpers/vocabulary-exceptions');

const { editorChecks, EDITOR_CHECKS, MAX_EDITOR_CHECKS } = loadConverter();
const ORDER = ['headerFooter', 'pageBackground', 'hangingIndent', 'tabStops', 'tableLayout', 'tallRows', 'tableMergesBorders',
    'automaticLists', 'dashNumbering', 'superscriptStrike', 'astralCharacters'];

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const cell = (text, tcPr = '') => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(r(text))}</w:tc>`;
const SINGLE = edges => edges.map(edge => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('');
const ALL_BORDERS = `<w:tblBorders>${SINGLE(['top', 'left', 'bottom', 'right', 'insideH', 'insideV'])}</w:tblBorders>`;
/** A table with every edge drawn, so only its layout needs a check; `tblPr` adds to its properties */
const table = (rows, { tblPr = ALL_BORDERS, columns = 2 } = {}) =>
    `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows}</w:tbl>`;
const row = (cells, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells}</w:tr>`;
const header = inner => ({
    parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner }],
    sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
});
const footer = inner => ({
    parts: [{ name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner }],
    sectPr: '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
});
const DASH_NUMBERING = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1-"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
const numbered = text => p(r(text), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');

/** The checks of a document body, as [id, count] pairs */
async function checksOf(body, options) {
    const { checks } = await convertBody(body, options);
    return checks.map(({ id, count }) => [id, count]);
}

const ids = checks => checks.map(([id]) => id);

test('the checks are listed in a fixed order, each with its own message key', () => {
    assert.deepEqual(Array.from(EDITOR_CHECKS, check => check.id), ORDER);
    assert.equal(MAX_EDITOR_CHECKS, 11);
    assert.ok(EDITOR_CHECKS.length <= MAX_EDITOR_CHECKS);
});

test('a document of plain paragraphs needs no check', async () => {
    assert.deepEqual(await checksOf(p(r('Sayın Mahkeme,')) + p(r('Dilekçe metni, ', '<w:b/>') + r('altı çizili', '<w:u w:val="single"/>')) +
        p(r('Ortalanmış'), '<w:jc w:val="center"/><w:ind w:left="720" w:firstLine="360"/>')), []);
});

test('a header or a footer asks for a check of them on every page, without a count', async () => {
    assert.deepEqual(await checksOf(p(r('Metin')), header(p(r('ANTET')))), [['headerFooter', null]]);
    assert.deepEqual(await checksOf(p(r('Metin')), footer(p(r('Sayfa altı')))), [['headerFooter', null]]);
    const both = header(p(r('ANTET')));
    both.parts.push(...footer(p(r('Alt'))).parts);
    both.sectPr += footer('').sectPr;
    assert.deepEqual(await checksOf(p(r('Metin')), both), [['headerFooter', null]]);
});

test('a page background picture asks for a check of it, without a count', () => {
    const xml = '<template><content><![CDATA[x]]></content><properties><bgImage bgImageData="iVBO" /></properties><elements /></template>';
    assert.deepEqual(Array.from(editorChecks(xml), ({ id, count }) => [id, count]), [['pageBackground', null]]);
});

test('a hanging indent (a negative FirstLineIndent) asks for a check, counted by paragraph', async () => {
    const hanging = text => p(r(text), '<w:ind w:left="1440" w:hanging="720"/>');
    // A hanging indent also writes its implicit tab stop at the left indent
    assert.deepEqual(await checksOf(hanging('DAVACI')), [['hangingIndent', null], ['tabStops', null]]);
    assert.deepEqual(await checksOf(hanging('DAVACI') + hanging('DAVALI') + p(r('Metin'))), [['hangingIndent', 2], ['tabStops', 2]]);
    // A positive first-line indent is not one
    assert.deepEqual(await checksOf(p(r('Metin'), '<w:ind w:firstLine="720"/>')), []);
});

test('tab stops (TabSet) ask for a check of aligned text, counted by paragraph', async () => {
    const tabbed = text => p(r('Ad') + TAB + r(text), '<w:tabs><w:tab w:val="left" w:pos="2268"/></w:tabs>');
    assert.deepEqual(await checksOf(tabbed('Ali')), [['tabStops', null]]);
    assert.deepEqual(await checksOf(tabbed('Ali') + tabbed('Veli') + tabbed('Ayşe')), [['tabStops', 3]]);
    // A tab with no stops of its own still gets Word's default stops
    assert.deepEqual(await checksOf(p(r('Ad') + TAB + r('Ali'))), [['tabStops', null]]);
    // No tab, no stops: no TabSet
    assert.deepEqual(await checksOf(p(r('Ad Ali'))), []);
});

test('a table asks for a check of its layout, counted by table; a repeated header row is one of its own', async () => {
    const plain = table(row(cell('A') + cell('B')) + row(cell('C') + cell('D')));
    assert.deepEqual(await checksOf(plain), [['tableLayout', null]]);
    assert.deepEqual(await checksOf(plain + p(r('Ara')) + plain), [['tableLayout', 2]]);
    const { doc, checks } = await convertBody(table(row(cell('Başlık') + cell('Tutar'), '<w:tblHeader/>') + row(cell('A') + cell('1'))));
    assert.equal(doc.querySelectorAll('row[rowType="headerRow"]').length, 1);
    assert.deepEqual(checks.map(check => check.id), ['tableLayout']);
});

test('a row with more text than a page asks for a check that it goes on over the next one', async () => {
    const long = Array.from({ length: 12 }, () => 'Uzun hücre metni. '.repeat(20));
    const tall = `<w:tc>${long.map(text => p(r(text))).join('')}</w:tc>`;
    const short = `<w:tc>${long.slice(0, 2).map(text => p(r(text))).join('')}</w:tc>`;
    assert.deepEqual(await checksOf(table(row(cell('A') + tall) + row(cell('B') + cell('C')))), [['tableLayout', null], ['tallRows', null]]);
    assert.deepEqual(await checksOf(table(row(cell('A') + tall) + row(cell('B') + tall))), [['tableLayout', null], ['tallRows', 2]]);
    // The same text over several rows
    assert.deepEqual(await checksOf(table(row(cell('A') + short) + row(cell('B') + short))), [['tableLayout', null]]);
});

test('a row is measured against its own page: a landscape one has less room for it', async () => {
    const rowOf = count => table(row(cell('A') + `<w:tc>${p(r('Satır')).repeat(count)}</w:tc>`));
    const page = (width, height, orient = '') => ({ sectPr: `<w:pgSz w:w="${width}" w:h="${height}"${orient}/>` });
    const landscape = page(16838, 11906, ' w:orient="landscape"');
    const isListed = async (count, options) => ids(await checksOf(rowOf(count), options)).includes('tallRows');
    // Forty lines of 12 points fit on an upright page only, twenty on both
    assert.equal(await isListed(40, landscape), true);
    assert.equal(await isListed(40, page(11906, 16838)), false);
    assert.equal(await isListed(20, landscape), false);
    // An orientation that is missing or unknown counts as upright
    const { xml } = await convertBody(rowOf(40), landscape);
    for (const value of ['', ' paperOrientation="2"']) {
        const other = xml.replace(/ paperOrientation="0"/, value);
        assert.notEqual(other, xml);
        assert.equal(Array.from(editorChecks(other)).some(({ id }) => id === 'tallRows'), false);
    }
});

test('merged cells and cell borders ask for a check, whichever writes them', async () => {
    const cases = {
        // colspan
        'a horizontal merge': table(row(cell('Birleşik', '<w:gridSpan w:val="2"/>')) + row(cell('A') + cell('B'))),
        // the empty cell left where a vertical merge continues
        'a vertical merge': table(row(cell('Üst', '<w:vMerge w:val="restart"/>') + cell('B')) + row(cell('', '<w:vMerge/>') + cell('D')),
            { tblPr: '' }),
        // border="borderNone" on the table
        'a table with no edges': table(row(cell('İmza') + cell('İmza'))
            , { tblPr: `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge => `<w:${edge} w:val="nil"/>`).join('')}</w:tblBorders>` }),
        // borderSpec on a cell
        'a cell drawing some of its edges': table(row(cell('A', `<w:tcBorders>${SINGLE(['top'])}<w:bottom w:val="nil"/><w:left w:val="nil"/><w:right w:val="nil"/></w:tcBorders>`) + cell('B')))
    };
    for (const [what, body] of Object.entries(cases)) {
        const checks = await checksOf(body);
        assert.deepEqual(ids(checks), ['tableLayout', 'tableMergesBorders'], what);
    }
});

test('the vertical merge check finds the continuation cell, not an empty Word cell', async () => {
    const { doc } = await convertBody(table(row(cell('A') + cell('')) + row(cell('C') + cell('D'))));
    assert.equal(doc.querySelectorAll('cell[colspan], cell[borderSpec], cell[border]').length, 0);
    assert.deepEqual(ids(await checksOf(table(row(cell('A') + cell('')) + row(cell('C') + cell('D'))))), ['tableLayout']);
});

test('“1-” numbering (NUMBER_TYPE_NUMBER_TRE) asks for a check of the list numbers', async () => {
    const options = { numbering: DASH_NUMBERING };
    assert.deepEqual(await checksOf(numbered('Birinci') + numbered('İkinci'), options), [['automaticLists', 2], ['dashNumbering', 2]]);
    const dotted = DASH_NUMBERING.replace('%1-', '%1.');
    assert.deepEqual(await checksOf(numbered('Birinci'), { numbering: dotted }), [['automaticLists', null]]);
});

test('automatic list items, numbered or bulleted, ask for a check of their markers and indents; markers written as text don\'t', async () => {
    const bullets = DASH_NUMBERING.replace('decimal', 'bullet').replace('%1-', '•');
    assert.deepEqual(await checksOf(numbered('Birinci') + p(r('Ara')) + numbered('İkinci'), { numbering: bullets }), [['automaticLists', 2]]);
    const written = DASH_NUMBERING.replace('%1-', '(%1)');
    assert.deepEqual(ids(await checksOf(numbered('Birinci'), { numbering: written })), ['hangingIndent', 'tabStops']);
});

test('superscript and strikethrough ask for one check, counted by run; a note mark is superscript', async () => {
    assert.deepEqual(await checksOf(p(r('m') + r('2', '<w:vertAlign w:val="superscript"/>'))), [['superscriptStrike', null]]);
    assert.deepEqual(await checksOf(p(r('eski', '<w:strike/>') + r('yeni') + r('iptal', '<w:dstrike/>'))), [['superscriptStrike', 2]]);
    const footnoteRef = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const checks = await checksOf(p(r('Metin') + footnoteRef), { footnotes: { 1: p(r('Dipnot metni')) } });
    assert.ok(ids(checks).includes('superscriptStrike'));
    // Subscript is approximated and reported as a note; it writes neither
    assert.deepEqual(await checksOf(p(r('H') + r('2', '<w:vertAlign w:val="subscript"/>') + r('O'))), []);
});

test('a character outside the BMP (an emoji) asks for a check of the formatting after it, counted', async () => {
    assert.deepEqual(await checksOf(p(r('Onay 👍 verildi'))), [['astralCharacters', null]]);
    assert.deepEqual(await checksOf(p(r('😀 ve 𝐀 ile 🎉'))), [['astralCharacters', 3]]);
    // Turkish letters and other BMP characters are not
    assert.deepEqual(await checksOf(p(r('İĞÜŞÖÇığüşöç € № ✓'))), []);
});

// A page-sized picture behind the text of the header
const PAGE_PICTURE = '<w:p><w:r><w:drawing><wp:anchor behindDoc="1"><wp:extent cx="7560310" cy="10692130"/><wp:wrapNone/><a:graphic>' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdPage"/>' +
    '</pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';

test('a document with every construct gets every check once, in the fixed order', async () => {
    const options = { numbering: DASH_NUMBERING, ...header(PAGE_PICTURE + p(r('ANTET'))) };
    options.parts[0].rels = { rIdPage: 'media/page.png' };
    options.files = { 'word/media/page.png': Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]) };
    const body = p(r('Emoji 🙂')) + numbered('Birinci') + p(r('DAVACI'), '<w:ind w:left="1440" w:hanging="720"/>') +
        p(r('eski', '<w:strike/>')) + table(row(`<w:tc>${p(r('Satır')).repeat(60)}</w:tc>`), { columns: 1 }) +
        table(row(cell('Birleşik', '<w:gridSpan w:val="2"/>')) + row(cell('A') + cell('B'))) +
        p(r('Ad') + TAB + r('Ali'), '<w:tabs><w:tab w:val="left" w:pos="2268"/></w:tabs>');
    const checks = await checksOf(body, options);
    assert.deepEqual(ids(checks), ORDER);
    assert.equal(new Set(ids(checks)).size, checks.length);
});

test('the list is capped, even if more checks are ever added', () => {
    const context = loadConverter();
    // Checks that are always found, more than the cap, after the eleven real ones (which this XML doesn't need)
    for (let i = 0; i < 12; i++) context.EDITOR_CHECKS.push({ id: `extra${i}`, covers: [], counted: false, count: () => 1 });
    const xml = '<template format_id="1.8"><content><![CDATA[x]]></content><elements resolver="hvl-default"/></template>';
    const checks = context.editorChecks(xml);
    assert.equal(checks.length, 11);
    assert.deepEqual(Array.from(checks, check => check.id), Array.from({ length: 11 }, (_, i) => `extra${i}`));
});

test('XML that is missing or does not parse needs no check', () => {
    for (const xml of [undefined, null, '', '<template><content>', 42]) assert.deepEqual(Array.from(editorChecks(xml)), []);
});

/**
 * The smallest content.xml with one element carrying one attribute, beside a plain paragraph
 * @param {string} element
 * @param {string} attribute
 * @param {string} value
 */
const xmlWith = (element, attribute, value) => '<?xml version="1.0" encoding="UTF-8" ?><template format_id="1.8">' +
    '<content><![CDATA[x]]></content><elements resolver="hvl-default">' +
    '<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="0" length="1" /></paragraph>' +
    `<${element} ${attribute}="${value}"></${element}></elements></template>`;

test('every unverified attribute and value the vocabulary test allows maps to a check that finds it', () => {
    const covers = EDITOR_CHECKS.flatMap(check => check.covers.map(entry => {
        const [element, rest] = entry.split(' ');
        const [attribute, value] = rest.split('=');
        return { id: check.id, element, attribute, value };
    }));
    const exceptions = [
        ...Object.entries(UNDOCUMENTED_EXCEPTIONS).flatMap(([element, attributes]) =>
            attributes.map(attribute => ({ element, attribute, value: null }))),
        ...Object.entries(UNDOCUMENTED_VALUE_EXCEPTIONS).flatMap(([name, values]) => {
            const [element, attribute] = name.split(' ');
            return values.map(value => ({ element, attribute, value }));
        })
    ];
    assert.equal(exceptions.length, 4, 'superscript, strikethrough, NUMBER_TYPE_NUMBER_TRE and table borderNone');

    for (const { element, attribute, value } of exceptions) {
        const name = `<${element} ${attribute}${value === null ? '' : `="${value}"`}>`;
        const cover = covers.find(entry => entry.element === element && entry.attribute === attribute &&
            (value === null || entry.value === value));
        assert.ok(cover, `${name} is unverified in the UYAP editor, but no editor check covers it: add it to a check's covers in js/editor-checks.js`);
        const found = Array.from(editorChecks(xmlWith(element, attribute, value === null ? cover.value : value)), check => check.id);
        assert.ok(found.includes(cover.id), `the ${cover.id} check covers ${name} but doesn't find it`);
    }

    // And no check claims to cover what it doesn't find
    for (const { id, element, attribute, value } of covers) {
        assert.ok(Array.from(editorChecks(xmlWith(element, attribute, value)), check => check.id).includes(id),
            `${id} covers <${element} ${attribute}="${value}"> but doesn't find it`);
    }
});

test('every check has Turkish and English text, worded as what to look at in the editor', async () => {
    const { strings } = await loadPage();
    for (const key of ['checks.title', 'checks.help', ...ORDER.map(id => `checks.${id}`)]) {
        assert.ok(strings.tr[key] && strings.en[key], `${key} in tr and en`);
    }
    for (const id of ORDER) {
        assert.match(strings.tr[`checks.${id}`], /kontrol edin\.$/, `tr checks.${id}`);
        assert.match(strings.en[`checks.${id}`], /: check /, `en checks.${id}`);
    }
});

test('the synthetic petitions get the checks their constructs call for', async () => {
    const got = {};
    for (const petition of petitions) {
        const { checks } = await convertBody(petition.body, petition.options);
        got[petition.name] = checks.map(({ id, count }) => (count === null ? id : `${id} (${count})`));
    }
    assert.deepEqual(got, {
        // Party blocks: hanging indents and their tab stops. Automatic lists. Two footnotes: their marks and their numbers
        'dava dilekçesi': ['hangingIndent (4)', 'tabStops (4)', 'automaticLists (7)', 'superscriptStrike (4)'],
        'icra/itiraz dilekçesi': ['hangingIndent (3)', 'tabStops (4)', 'automaticLists (5)'],
        // A table with vertical and horizontal merges, and `1-` lists
        'ekli tablo dilekçesi': ['hangingIndent (2)', 'tabStops (2)', 'tableLayout', 'tableMergesBorders (3)', 'automaticLists (3)', 'dashNumbering (3)'],
        // A borderless signature table
        'cevap dilekçesi': ['hangingIndent (4)', 'tabStops (4)', 'tableLayout', 'tableMergesBorders (4)', 'automaticLists (9)', 'dashNumbering (3)']
    });
});
