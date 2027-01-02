const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');
const { loadPage } = require('./helpers/page');

// A Word paragraph can start or end inside the page margin: a negative left or right indent
// (w:left/w:start, w:right/w:end, directly or through its style chain), which dragging the ruler's
// indent markers past the margin gives. Petitions do it to fit a long court heading on one line.
// The UDF's indents aren't negative, so such a paragraph is written at the margin, its first line
// kept where it is from the margin when that is at or right of it, and reported (marginIndents).

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const ind = attrs => `<w:ind ${Object.entries(attrs).map(([name, value]) => `w:${name}="${value}"`).join(' ')}/>`;
const CENTER = '<w:jc w:val="center"/>';
const paragraphStyle = (id, pPr) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:pPr>${pPr}</w:pPr></w:style>`;
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:pict><v:shape style="width:200pt;height:50pt"><v:textbox><w:txbxContent>' +
    `${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;

// A centred court heading, pulled into both margins to fit one line. Centred and in capitals, it is
// also the heading the paragraphs after it are located under.
const HEADING = 'T.C. ANKARA 5. ASLİYE HUKUK MAHKEMESİ';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const occurrences = (parsed, code) => (plain(parsed.findings).find(f => f.code === code) || { occurrences: [] }).occurrences;

/** Alignment, LeftIndent, RightIndent, FirstLineIndent and TabSet of the one UDF paragraph holding this text */
function layoutOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    const para = found[0].closest('paragraph');
    return {
        alignment: para.getAttribute('Alignment'),
        left: para.getAttribute('LeftIndent'),
        right: para.getAttribute('RightIndent'),
        firstLine: para.getAttribute('FirstLineIndent'),
        tabSet: para.getAttribute('TabSet')
    };
}

/** Every LeftIndent and RightIndent the converted document writes */
const sideIndents = ({ doc }) => [...doc.querySelectorAll('paragraph')]
    .flatMap(para => [para.getAttribute('LeftIndent'), para.getAttribute('RightIndent')]);

test('the issue\'s cases are written at the margin, each with one marginIndents note', async () => {
    const result = await convertBody(
        p(r(HEADING), CENTER + ind({ left: -567, right: -567 })) +
        p(r('Stilden'), '<w:pStyle w:val="Pulled"/>') +
        p(r('Başı ve sonu'), ind({ start: -567, end: -200 })) +
        p(r('İlk satır geri'), ind({ left: -567, firstLine: 567 })) +
        p(r('İlk satır ileri'), ind({ left: -567, firstLine: 1134 })) +
        tbl(p(r('Hücre'), ind({ left: -108 }))),
        { styles: paragraphStyle('Pulled', ind({ left: -284 })) });

    const at = (left, right, firstLine = null, alignment = '0') => ({ alignment, left, right, firstLine, tabSet: null });
    assert.deepEqual(layoutOf(result, HEADING), at('0.0', '0.0', null, '1'));
    assert.deepEqual(layoutOf(result, 'Stilden'), at('0.0', '0.0'));
    assert.deepEqual(layoutOf(result, 'Başı ve sonu'), at('0.0', '0.0'));
    // The first line starts at max(L + F, 0) from the margin
    assert.deepEqual(layoutOf(result, 'İlk satır geri'), at('0.0', '0.0'));
    assert.deepEqual(layoutOf(result, 'İlk satır ileri'), at('0.0', '0.0', '28.4'));
    assert.deepEqual(layoutOf(result, 'Hücre'), at('0.0', '0.0'));
    assert.ok(sideIndents(result).every(value => !value.startsWith('-')), JSON.stringify(sideIndents(result)));

    assert.deepEqual(findingSummaries(result.parsed.findings), [
        { code: 'marginIndents', count: 6, examples: [HEADING, 'Stilden', 'Başı ve sonu'] }
    ]);
    assert.deepEqual(occurrences(result.parsed, 'marginIndents'), [
        { example: HEADING, location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'Stilden', location: { kind: 'paragraph', paragraph: 2, heading: HEADING } },
        { example: 'Başı ve sonu', location: { kind: 'paragraph', paragraph: 3, heading: HEADING } },
        { example: 'İlk satır geri', location: { kind: 'paragraph', paragraph: 4, heading: HEADING } },
        { example: 'İlk satır ileri', location: { kind: 'paragraph', paragraph: 5, heading: HEADING } }
    ]);
});

test('only the negative side moves: a positive other side and a first line right of the margin stay', async () => {
    const result = await convertBody(
        p(r('Sol içeride'), ind({ left: 720, right: -567 })) +
        p(r('Sağ içeride'), ind({ left: -567, right: 720, firstLine: 1440 })));

    assert.deepEqual(layoutOf(result, 'Sol içeride'), { alignment: '0', left: '36.0', right: '0.0', firstLine: null, tabSet: null });
    assert.deepEqual(layoutOf(result, 'Sağ içeride'), { alignment: '0', left: '0.0', right: '36.0', firstLine: '43.7', tabSet: null });
    assert.deepEqual(findingSummaries(result.parsed.findings), [
        { code: 'marginIndents', count: 2, examples: ['Sol içeride', 'Sağ içeride'] }
    ]);
});

test('a hanging paragraph pulled into the margin starts every line at the margin, with no implied stop', async () => {
    const result = await convertBody(p(r('DAVACI') + TAB + r(': Ahmet'), ind({ left: -567, hanging: 360 })));
    const layout = layoutOf(result, 'DAVACI');
    assert.equal(layout.left, '0.0');
    assert.equal(layout.firstLine, null);
    // The tab still gets Word's default stops, measured from the margin
    assert.ok(layout.tabSet.startsWith('36.0:0:0,'), layout.tabSet);
    assert.deepEqual(findingSummaries(result.parsed.findings), [
        { code: 'marginIndents', count: 1, examples: ['DAVACI: Ahmet'] }
    ]);
});

test('tab stops are measured from the margin, so they don\'t move', async () => {
    const result = await convertBody(p(r('Ad') + TAB + r('Soyad'),
        '<w:tabs><w:tab w:val="left" w:pos="1985"/></w:tabs>' + ind({ left: -567 })));
    assert.equal(layoutOf(result, 'Ad').tabSet.split(',')[0], '99.3:0:0');
    assert.equal(layoutOf(result, 'Ad').left, '0.0');
});

test('an indent that rounds to 0 points moves nothing and gives no note', async () => {
    const result = await convertBody(p(r('Bir twip'), ind({ left: -1, right: -9 })));
    assert.deepEqual(layoutOf(result, 'Bir twip'), { alignment: '0', left: '0.0', right: '0.0', firstLine: null, tabSet: null });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a hanging indent past the margin with no negative left indent keeps its behavior and gives no note', async () => {
    const result = await convertBody(
        p(r('Asılı'), ind({ left: 0, hanging: 360 })) +
        p(r('Kesilen'), ind({ left: 360, hanging: 720 })));
    assert.deepEqual(layoutOf(result, 'Asılı'), { alignment: '0', left: '0.0', right: '0.0', firstLine: null, tabSet: null });
    assert.deepEqual(layoutOf(result, 'Kesilen'), { alignment: '0', left: '18.0', right: '0.0', firstLine: '-18.0', tabSet: '18.0:0:0' });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a paragraph whose own indent overrides a negative style indent gives no note', async () => {
    const result = await convertBody(p(r('Düzeltilmiş'), '<w:pStyle w:val="Pulled"/>' + ind({ left: 0, right: 0 })),
        { styles: paragraphStyle('Pulled', ind({ left: -567, right: -567 })) });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('in a table cell, a text box, the header, the footer and a footnote, each pulled paragraph is clamped and located', async () => {
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Antet'), CENTER + ind({ left: -567, right: -567 })) };
    const footer = { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1',
        inner: p(r('Alt bilgi'), ind({ right: -284 })) };
    const pulled = ind({ left: -567 });
    const result = await convertBody(
        p(r('Metin') + footnoteRef(1)) +
        tbl(p(r('Hücrede'), pulled)) +
        p(r('Çapa') + textBox(p(r('Kutuda'), pulled))), {
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>',
            parts: [header, footer],
            footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Dipnotta'), ind({ left: -567, right: -567 })) }
        });

    for (const text of ['Hücrede', 'Kutuda', 'Antet', 'Alt bilgi']) {
        const layout = layoutOf(result, text);
        assert.deepEqual([layout.left, layout.right], ['0.0', '0.0'], text);
    }
    assert.ok(sideIndents(result).every(value => !value.startsWith('-')), JSON.stringify(sideIndents(result)));

    assert.deepEqual(occurrences(result.parsed, 'marginIndents'), [
        { example: 'Antet', location: { kind: 'header' } },
        { example: 'Alt bilgi', location: { kind: 'footer' } },
        { example: 'Dipnotta', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } },
        { example: 'Hücrede', location: { kind: 'cell', table: 1, row: 1, cell: 1 } },
        { example: 'Kutuda', location: { kind: 'paragraph', paragraph: 2 } }
    ]);
    assert.equal(plain(result.parsed.findings).find(f => f.code === 'marginIndents').count, 5);
});

test('a pulled paragraph that shows nothing gives no note; one with a line, a border or a marker does', async () => {
    const PULLED = ind({ left: -284, right: -567 });
    const count = async (runs, pPr = '', options) => occurrences((await convertBody(p(r('Metin')) + p(runs, pPr + PULLED), options)).parsed, 'marginIndents').length;
    assert.equal(await count(''), 0);
    assert.equal(await count(r('  ') + TAB), 0);
    assert.equal(await count(r('Yazı')), 1);
    assert.equal(await count('<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r>'), 1);
    assert.equal(await count(TAB, '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="5000"/></w:tabs>'), 1);
    assert.equal(await count('', '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="auto"/></w:pBdr>'), 1);
    assert.equal(await count('', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>', {
        numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
            '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    }), 1);

    // An empty line of a footnote alike
    const note = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Dipnot')) + p('', PULLED) + p(r('Devamı')) }
    });
    assert.deepEqual(occurrences(note.parsed, 'marginIndents'), []);
});

test('the note is listed with the layout notes, on the page and in the saved receipt, in both languages', async () => {
    const { parsed } = await convertBody(p(r(HEADING), CENTER + ind({ left: -567, right: -567 })) + p(r('Davacı')));
    const findings = plain(parsed.findings);
    assert.deepEqual(findings.map(f => f.code), ['marginIndents']);

    for (const lang of ['tr', 'en']) {
        const { window, document, strings, run } = await loadPage({ app: true, url: `https://word-to-udf.test/?lang=${lang}` });
        assert.equal(window.app.showNotes(findings), 1);
        const group = document.querySelector('#conversionNotesList > .conversion-notes-tier');
        assert.equal(group.dataset.tier, 'layout');
        assert.equal(group.querySelector('.conversion-notes-tier-title').textContent, strings[lang]['notes.tierLayout']);
        assert.equal(group.querySelector('li.conversion-note').dataset.code, 'marginIndents');

        const receipt = run('buildReceipt')({ source: { name: 'dilekce.docx', size: '1 KB', lastModified: 0, output: 'dilekce.udf' },
            convertedAt: 0, sourceHash: null, outputHash: null, findings });
        const lines = receipt.slice(1, -2).split('\r\n');
        const at = lines.indexOf(strings[lang]['notes.tierLayout']);
        assert.ok(at > 0, lines.join('\n'));
        assert.ok(lines.indexOf(`* ${strings[lang]['notes.marginIndents']}`) > at, lines.join('\n'));
        assert.ok(lines.some(line => line.includes(`“${HEADING}”`) || line.includes(`"${HEADING}"`)), lines.join('\n'));
    }
});

test('the first line is placed from the exact left indent, even one that rounds to 0 points', async () => {
    // -1 + 570 twips is 569 (28.45 pt), written where a stop at 569 twips is
    const result = await convertBody(p(r('Bir twip içeride'), ind({ left: -1, firstLine: 570 })));
    assert.deepEqual(layoutOf(result, 'Bir twip içeride'), { alignment: '0', left: '0.0', right: '0.0', firstLine: '28.5', tabSet: null });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

// The mark of a paragraph ended by Word's Style Separator, and a deleted paragraph mark
const SEPARATOR = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';
const DELETED_MARK = '<w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>';
const deletedRun = text => `<w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;

test('only a paragraph whose layout is written is reported: not one joined to the paragraph before it, nor one Accept All removes', async () => {
    const pulled = ind({ left: -567 });
    // Joined: the run-in heading's layout is written, so the pulled paragraph after it isn't reported
    const joinedIn = await convertBody(p(r('Başlık:'), SEPARATOR) + p(r(' metin'), pulled));
    assert.deepEqual(layoutOf(joinedIn, 'Başlık:').left, '0.0');
    assert.deepEqual(findingSummaries(joinedIn.parsed.findings).map(f => f.code), ['joinedParagraphs']);

    // The pulled paragraph's own layout is written when it comes first, so it is reported once
    const joinedFrom = await convertBody(p(r('Başlık:'), pulled + SEPARATOR) + p(r(' metin')));
    assert.deepEqual(occurrences(joinedFrom.parsed, 'marginIndents'),
        [{ example: 'Başlık: metin', location: { kind: 'paragraph', paragraph: 1 } }]);

    // A paragraph whose mark is a tracked deletion and that has nothing left is removed
    const removed = await convertBody(p(r('Önce')) + p(deletedRun('silinen'), pulled + DELETED_MARK) + p(r('Sonra')));
    assert.deepEqual(findingSummaries(removed.parsed.findings).map(f => f.code), ['trackedChanges']);

    // The same in the header
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Büro:'), SEPARATOR) + p(r(' Ad Soyad'), pulled) + p(deletedRun('silinen'), pulled + DELETED_MARK) + p(r('Adres'), pulled) };
    const inHeader = await convertBody(p(r('Metin')), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>', parts: [header]
    });
    assert.deepEqual(occurrences(inHeader.parsed, 'marginIndents'), [{ example: 'Adres', location: { kind: 'header' } }]);
});
