const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, assertTextInOrder, textOf } = require('./helpers');

// Footnote and endnote paragraphs keep the paragraph layout Word gives them (alignment, indents,
// spacing, line spacing and tab stops), resolved through the document defaults, the paragraph
// style chain (FootnoteText, EndnoteText and their w:basedOn) and the paragraph's own w:pPr, and
// written with the same attributes as a body paragraph with that layout.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const endnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`;
const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' ');
const endnoteMark = '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteRef/></w:r>' + r(' ');
const SEPARATOR = '────────────────────';
const PLAIN = { Alignment: '0', LeftIndent: '0.0', RightIndent: '0.0' };

/** A justified Normal, and a FootnoteText and EndnoteText based on it that set only their size, as in a typical petition */
const JUSTIFIED_STYLES = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    '<w:pPr><w:jc w:val="both"/></w:pPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>' +
    '<w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/><w:basedOn w:val="Normal"/>' +
    '<w:rPr><w:sz w:val="20"/></w:rPr></w:style>';

/** The attributes of a <paragraph>, as a plain object */
function attributes(paragraph) {
    return Object.fromEntries([...paragraph.attributes].map(attribute => [attribute.name, attribute.value]));
}

/**
 * The paragraphs of every notes section, in order, each with its text and attributes. A notes
 * section starts after its separator line and ends at the empty line before the next one, or at
 * a page break.
 */
function noteParagraphs({ doc, content }) {
    const result = [];
    let inNotes = false;
    for (const element of doc.querySelectorAll('elements > *')) {
        if (element.localName !== 'paragraph') {
            inNotes = false;
            continue;
        }
        const text = [...element.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('');
        if (text === SEPARATOR || text === '\n') {
            inNotes = text === SEPARATOR;
            continue;
        }
        if (inNotes) result.push({ text, attributes: attributes(element) });
    }
    return result;
}

/** The body paragraph holding a text, with its attributes */
function bodyParagraph({ doc, content }, text) {
    const paragraph = [...doc.querySelectorAll('elements > paragraph')].find(element =>
        [...element.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('') === text);
    assert.ok(paragraph, `no paragraph holds ${JSON.stringify(text)}`);
    return attributes(paragraph);
}

const occurrencesOf = (parsed, code) => {
    const finding = JSON.parse(JSON.stringify(parsed.findings)).find(entry => entry.code === code);
    return finding ? finding.occurrences : [];
};

test('a footnote paragraph\'s own w:jc is its Alignment: both is 3, center 1, right 2, distribute 3', async () => {
    for (const [val, alignment] of [['both', '3'], ['center', '1'], ['right', '2'], ['distribute', '3'], ['end', '2']]) {
        const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
            footnotes: { 1: p(footnoteMark + r('Yargıtay kararı'), `<w:jc w:val="${val}"/>`) }
        });
        const [note] = noteParagraphs(result);
        assert.equal(note.text, '1. Yargıtay kararı');
        assert.deepEqual(note.attributes, { ...PLAIN, Alignment: alignment }, val);
    }
});

test('a FootnoteText based on a justified Normal justifies its notes: the style chain is resolved', async () => {
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        styles: JUSTIFIED_STYLES,
        footnotes: { 1: p(footnoteMark + r('Danıştay kararı'), '<w:pStyle w:val="FootnoteText"/>') }
    });
    const [note] = noteParagraphs(result);
    assert.equal(note.text, '1. Danıştay kararı');
    assert.deepEqual(note.attributes, { ...PLAIN, Alignment: '3' });
    // The note's own size is still the style's
    assert.ok(result.xml.includes('size="10"'));
});

test('the document defaults\' paragraph properties reach note paragraphs, and the paragraph\'s own w:pPr wins over its style', async () => {
    const styles = '<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
        JUSTIFIED_STYLES;
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        styles,
        footnotes: { 1: p(footnoteMark + r('Sola'), '<w:pStyle w:val="FootnoteText"/><w:jc w:val="left"/>') }
    });
    const [note] = noteParagraphs(result);
    assert.deepEqual(note.attributes, { ...PLAIN, SpaceBelow: '8.0', LineSpacing: '0.08' });
});

test('a hanging indent in a note is written exactly as the same w:ind on a body paragraph, implied tab stop included', async () => {
    const ind = '<w:ind w:left="720" w:hanging="360"/>';
    const result = await convertBody(p(r('Gövde') + footnoteRef(1), ind), {
        footnotes: { 1: p(footnoteMark + r('Asılı'), ind) }
    });
    const body = bodyParagraph(result, 'Gövde1');
    assert.equal(body.LeftIndent, '36.0');
    assert.equal(body.FirstLineIndent, '-18.0');
    const [note] = noteParagraphs(result);
    assert.equal(note.text, '1. Asılı');
    assert.deepEqual(note.attributes, body);
    assert.equal(note.attributes.TabSet, '36.0:0:0');
});

test('a tab after a footnote or endnote mark is kept instead of a generated space, so hanging layouts align to their stop', async () => {
    const hanging = '<w:ind w:left="720" w:hanging="720"/>';
    const result = await convertBody(p(r('Gövde') + footnoteRef(1) + endnoteRef(1)), {
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + TAB + r('Asılı dipnot'), hanging) },
        endnotes: { 1: p('<w:r><w:endnoteRef/></w:r>' + TAB + r('Asılı son not'), hanging) }
    });
    const [foot, end] = noteParagraphs(result);
    assert.equal(foot.text, '1.\tAsılı dipnot');
    assert.equal(foot.attributes.LeftIndent, '36.0');
    assert.equal(foot.attributes.FirstLineIndent, '-36.0');
    assert.ok(foot.attributes.TabSet.startsWith('36.0:0:0,'));
    assert.equal(end.text, 'i.\tAsılı son not');
    assert.equal(end.attributes.LeftIndent, '36.0');
    assert.equal(end.attributes.FirstLineIndent, '-36.0');
    assert.ok(end.attributes.TabSet.startsWith('36.0:0:0,'));
    const tabEls = [...result.doc.querySelectorAll('elements > paragraph > tab')];
    assert.equal(tabEls.length, 2);
});

test('right and first-line indents, w:start and w:end included, are written as in the body', async () => {
    const ind = '<w:ind w:start="567" w:end="283" w:firstLine="284"/>';
    const result = await convertBody(p(r('Gövde') + footnoteRef(1), ind), {
        footnotes: { 1: p(footnoteMark + r('Girintili'), ind) }
    });
    const body = bodyParagraph(result, 'Gövde1');
    const [note] = noteParagraphs(result);
    assert.deepEqual(note.attributes, body);
    assert.deepEqual(note.attributes, { ...PLAIN, LeftIndent: '28.4', RightIndent: '14.2', FirstLineIndent: '14.2' });
});

test('space before and after and auto line spacing in a note give the same SpaceAbove, SpaceBelow and LineSpacing as in the body', async () => {
    const spacing = '<w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>';
    const result = await convertBody(p(r('Gövde') + footnoteRef(1), spacing), {
        footnotes: { 1: p(footnoteMark + r('Aralıklı'), spacing) }
    });
    const body = bodyParagraph(result, 'Gövde1');
    const [note] = noteParagraphs(result);
    assert.deepEqual(note.attributes, body);
    assert.deepEqual(note.attributes, { ...PLAIN, SpaceAbove: '6.0', SpaceBelow: '12.0', LineSpacing: '0.5' });
});

test('a note paragraph\'s tab stops are its TabSet, as on a body paragraph, through its style\'s stops too', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/>' +
        '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs></w:pPr></w:style>';
    const tabs = '<w:pStyle w:val="FootnoteText"/><w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>';
    const result = await convertBody(p(r('Gövde') + TAB + r('sekme') + footnoteRef(1), tabs), {
        styles,
        footnotes: { 1: p(footnoteMark + r('Esas') + TAB + r('2020/1'), tabs) }
    });
    const body = bodyParagraph(result, 'Gövde\tsekme1');
    const [note] = noteParagraphs(result);
    assert.equal(note.text, '1. Esas\t2020/1');
    assert.equal(note.attributes.TabSet, '100.0:0:0,450.0:2:1,468.0:0:0,504.0:0:0');
    assert.deepEqual(note.attributes, body);
    assert.deepEqual(occurrencesOf(result.parsed, 'tabStops'), []);
});

test('an exact line height in a note is lineSpacing and a bar tab tabStops, once per converted reference, located at the reference', async () => {
    const result = await convertBody(p(r('Bir') + footnoteRef(1)) + p(r('İki') + footnoteRef(1)) + p(r('Üç') + endnoteRef(1)), {
        footnotes: {
            1: p(footnoteMark + r('Tam satır'), '<w:spacing w:line="240" w:lineRule="exact"/>') +
                p(r('Çubuklu') + TAB + r('sekme'), '<w:tabs><w:tab w:val="bar" w:pos="1000"/><w:tab w:val="left" w:pos="2000"/></w:tabs>')
        },
        endnotes: { 1: p(endnoteMark + r('Alt çizgi'), '<w:tabs><w:tab w:val="left" w:leader="underscore" w:pos="3000"/></w:tabs>') }
    });
    const at = (paragraph, kind) => ({ kind: 'paragraph', paragraph, note: { kind } });
    assert.deepEqual(occurrencesOf(result.parsed, 'lineSpacing'), [
        { example: 'Tam satır', location: at(1, 'footnote') },
        { example: 'Tam satır', location: at(2, 'footnote') }
    ]);
    assert.deepEqual(occurrencesOf(result.parsed, 'tabStops'), [
        { example: 'Çubuklusekme', location: at(1, 'footnote') },
        { example: 'Çubuklusekme', location: at(2, 'footnote') },
        { example: 'Alt çizgi', location: at(3, 'endnote') }
    ]);
    // Examples are the paragraph's text without its tabs, as in the body. The exact 12 pt
    // line height is 0.04 over the single spacing of 10 pt text; the bar stop is left out, the other kept, and the paragraph that holds a
    // tab gets Word's default stops past it
    const defaultsPast100 = '108.0:0:0,144.0:0:0,180.0:0:0,216.0:0:0,252.0:0:0,288.0:0:0,324.0:0:0,360.0:0:0,396.0:0:0,432.0:0:0,468.0:0:0,504.0:0:0';
    const notes = noteParagraphs(result);
    assert.deepEqual(notes.map(note => note.attributes), [
        { ...PLAIN, LineSpacing: '0.04' }, { ...PLAIN, TabSet: `100.0:0:0,${defaultsPast100}` },
        { ...PLAIN, LineSpacing: '0.04' }, { ...PLAIN, TabSet: `100.0:0:0,${defaultsPast100}` },
        { ...PLAIN, TabSet: '150.0:0:2' }
    ]);
});

test('a note that is never referenced, or an empty one written as its placeholder, reports no layout finding', async () => {
    const exact = '<w:spacing w:line="240" w:lineRule="exact"/>';
    const result = await convertBody(p(r('Metin') + footnoteRef(2)), {
        footnotes: { 1: p(footnoteMark + r('Kullanılmayan'), exact), 2: p(footnoteMark, exact) }
    });
    assert.deepEqual(occurrencesOf(result.parsed, 'lineSpacing'), []);
    const [note] = noteParagraphs(result);
    assert.equal(note.text, '1. [Empty footnote]');
    assert.deepEqual(note.attributes, PLAIN);
});

test('each paragraph of a note gets its own layout, not the first one\'s', async () => {
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: {
            1: p(footnoteMark + r('Ortalı'), '<w:jc w:val="center"/><w:ind w:left="720"/><w:spacing w:after="240"/>') +
                p(r('Sağa'), '<w:jc w:val="right"/>') + p(r('Düz'))
        }
    });
    assert.deepEqual(noteParagraphs(result), [
        { text: '1. Ortalı', attributes: { ...PLAIN, Alignment: '1', LeftIndent: '36.0', SpaceBelow: '12.0' } },
        { text: 'Sağa', attributes: { ...PLAIN, Alignment: '2' } },
        { text: 'Düz', attributes: PLAIN }
    ]);
});

test('endnotes get their layout too, from EndnoteText', async () => {
    const result = await convertBody(p(r('Metin') + endnoteRef(1)), {
        styles: JUSTIFIED_STYLES,
        endnotes: { 1: p(endnoteMark + r('Son not'), '<w:pStyle w:val="EndnoteText"/><w:ind w:left="360"/>') }
    });
    const [note] = noteParagraphs(result);
    assert.equal(note.text, 'i. Son not');
    assert.deepEqual(note.attributes, { ...PLAIN, Alignment: '3', LeftIndent: '18.0' });
});

test('footnotes written before a manual page break keep their layout', async () => {
    const result = await convertBody(p(r('Önce') + footnoteRef(1) + PAGE_BREAK + r('Sonra') + footnoteRef(2)), {
        footnotes: {
            1: p(footnoteMark + r('İlk sayfa'), '<w:jc w:val="both"/><w:ind w:left="284"/>'),
            2: p(footnoteMark + r('İkinci sayfa'), '<w:jc w:val="center"/>')
        }
    });
    const elements = [...result.doc.querySelectorAll('elements > *')].map(element => element.localName);
    const pageBreak = elements.indexOf('page-break');
    assert.ok(pageBreak > 0);
    assert.deepEqual(noteParagraphs(result), [
        { text: '1. İlk sayfa', attributes: { ...PLAIN, Alignment: '3', LeftIndent: '14.2' } },
        { text: '2. İkinci sayfa', attributes: { ...PLAIN, Alignment: '1' } }
    ]);
});

test('a note with no paragraph properties anywhere is written exactly as before', async () => {
    const result = await convertBody(p(r('Metin') + footnoteRef(1) + endnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Düz dipnot')) + p(r('İkinci')) },
        endnotes: { 1: p(endnoteMark + r('Düz son not')) }
    });
    assert.deepEqual(noteParagraphs(result).map(note => note.attributes), [PLAIN, PLAIN, PLAIN]);
    assert.match(result.xml, /<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content [^>]*superscript="true" \/><content [^>]*\/><\/paragraph>/);
});

test('a paragraph joined to the next by a hidden mark keeps its own layout, with the space after of the one it joins', async () => {
    const hiddenMark = '<w:rPr><w:vanish/></w:rPr>';
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: {
            1: p(footnoteMark + r('Birinci '), `<w:jc w:val="center"/><w:spacing w:after="120"/>${hiddenMark}`) +
                p(r('ikinci'), '<w:jc w:val="right"/><w:spacing w:after="360"/>')
        }
    });
    assert.deepEqual(noteParagraphs(result), [
        { text: '1. Birinci ikinci', attributes: { ...PLAIN, Alignment: '1', SpaceBelow: '18.0' } }
    ]);
});

test('HTML auto spacing in a note keeps no space on its side, rather than the w:before it replaces', async () => {
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Web'), '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="200"/>') }
    });
    const [note] = noteParagraphs(result);
    assert.deepEqual(note.attributes, { ...PLAIN, SpaceBelow: '10.0' });
});

test('a table in a note takes its table style\'s paragraph properties, as a flattened table\'s text does', async () => {
    const styles = '<w:style w:type="table" w:styleId="Ortali"><w:name w:val="Ortali"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style>';
    const table = '<w:tbl><w:tblPr><w:tblStyle w:val="Ortali"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
        `<w:tr><w:tc>${p(r('Hücre'))}</w:tc></w:tr></w:tbl>`;
    const result = await convertBody(p(r('Metin') + footnoteRef(1)), {
        styles,
        footnotes: { 1: p(footnoteMark + r('Tablo:')) + table }
    });
    assert.deepEqual(noteParagraphs(result), [
        { text: '1. Tablo:', attributes: PLAIN },
        { text: 'Hücre', attributes: { ...PLAIN, Alignment: '1' } }
    ]);
});

test('a laid-out petition: offsets stay in bounds and the note text is unchanged', async () => {
    const result = await convertBody(
        p(r('Davacı vekili olarak') + footnoteRef(1), '<w:pStyle w:val="Normal"/>') + p(r('Sonuç') + endnoteRef(1)), {
            styles: JUSTIFIED_STYLES,
            footnotes: {
                1: p(footnoteMark + r('Yargıtay 3. HD, E. 2020/1'), '<w:pStyle w:val="FootnoteText"/>') +
                    p(r('Bkz.') + TAB + r('doktrin'), '<w:pStyle w:val="FootnoteText"/><w:ind w:left="720" w:hanging="360"/>')
            },
            endnotes: { 1: p(endnoteMark + r('Son not metni'), '<w:pStyle w:val="EndnoteText"/><w:spacing w:before="120"/>') }
        });
    assertTextInOrder(result.content, ['Davacı vekili olarak', '1', 'Sonuç', 'i', '1. ', 'Yargıtay 3. HD, E. 2020/1',
        'Bkz.', 'doktrin', 'i. ', 'Son not metni']);
    assert.deepEqual(noteParagraphs(result).map(note => note.attributes), [
        { ...PLAIN, Alignment: '3' },
        { ...PLAIN, Alignment: '3', LeftIndent: '36.0', FirstLineIndent: '-18.0', TabSet: '36.0:0:0,72.0:0:0,108.0:0:0,144.0:0:0,180.0:0:0,216.0:0:0,252.0:0:0,288.0:0:0,324.0:0:0,360.0:0:0,396.0:0:0,432.0:0:0,468.0:0:0,504.0:0:0' },
        { ...PLAIN, Alignment: '3', SpaceAbove: '6.0' }
    ]);
});
