const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A paragraph whose mark is hidden (w:vanish on the mark's w:pPr/w:rPr, or w:specVanish, which Word's
// Style Separator, Ctrl+Alt+Enter, writes) isn't shown: Word draws it and the next paragraph as one
// (ECMA-376 Part 1, 17.3.1.37). Legal templates use it for run-in headings, a numbered heading such as
// "1. OLAYLAR:" followed by its text on the same line. The two are written as one paragraph and
// reported (joinedParagraphs).

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = rPr => `<w:rPr>${rPr}</w:rPr>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;

// The mark of a paragraph ended by Word's Style Separator, and a mark only formatted as hidden
const SEPARATOR = mark('<w:vanish/><w:specVanish/>');
const HIDDEN = mark('<w:vanish/>');
const HEADING = '1. OLAYLAR:';
const BODY = ' Davacı ile davalı arasında kira sözleşmesi vardır.';
// How a finding's example shortens the joined text
const JOINED = '1. OLAYLAR: Davacı ile davalı arasında k…';

const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
// A numbered heading style, as legal templates define it: numbered through the style, bold, outline level 0
const HEADING_STYLE = NORMAL + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr>' +
    '<w:rPr><w:b/></w:rPr></w:style>';
const NUMBERING = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const codes = parsed => plain(parsed.findings).map(f => f.code);

// The text of each written <paragraph> under a selector, in order
const paragraphs = ({ doc, content }, scope = 'elements') => [...doc.querySelectorAll(`${scope} paragraph`)].map(paragraph =>
    [...paragraph.querySelectorAll('content')].map(el => textOf(el, content)).join(''));

// The <paragraph> holding the <content> with this text
const paragraphOf = ({ doc, content }, text) => {
    const all = [...doc.querySelectorAll('elements content')].filter(el => textOf(el, content) === text);
    assert.equal(all.length, 1, `one <content> for ${text}`);
    return all[0].closest('paragraph');
};

// The attributes of the one <content> whose text is text (offsets left out)
const attrs = ({ doc, content }, text) => {
    const all = [...doc.querySelectorAll('content')].filter(el => textOf(el, content) === text);
    assert.equal(all.length, 1, `one <content> for ${text}`);
    return Object.fromEntries([...all[0].attributes]
        .filter(a => !['startOffset', 'length'].includes(a.name)).map(a => [a.name, a.value]));
};

const paragraphAttrs = (paragraph, names) => Object.fromEntries(names.map(name => [name, paragraph.getAttribute(name)]));

test('the issue\'s reproduction: a style separator joins "1. OLAYLAR:" and its text into one paragraph, reported', async () => {
    const result = await convertBody(p(r(HEADING, '<w:b/>'), SEPARATOR) + p(r(BODY)) + p(r('Sonraki paragraf')));
    assert.deepEqual(paragraphs(result), [HEADING + BODY, 'Sonraki paragraf']);
    // Each run keeps its own formatting
    assert.equal(attrs(result, HEADING).bold, 'true');
    assert.equal(attrs(result, BODY).bold, undefined);
    assert.deepEqual(findingSummaries(result.parsed.findings), [
        { code: 'joinedParagraphs', count: 1, examples: [JOINED] }
    ]);
    // The joined paragraph counts as one body paragraph
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [
        { example: JOINED, location: { kind: 'paragraph', paragraph: 1 } }
    ]);
});

test('a numbered run-in heading keeps its number and bold run, and the body run its own formatting', async () => {
    const result = await convertBody(
        p(r('OLAYLAR'), '<w:pStyle w:val="Heading1"/>' + SEPARATOR) + p(r(BODY, '<w:i/>')) + p(r('Sonra')),
        { styles: HEADING_STYLE, numbering: NUMBERING });
    assert.deepEqual(paragraphs(result), ['OLAYLAR' + BODY, 'Sonra']);
    const joined = paragraphOf(result, 'OLAYLAR');
    assert.equal(joined, paragraphOf(result, BODY));
    assert.deepEqual(paragraphAttrs(joined, ['Numbered', 'NumberType', 'ListLevel']),
        { Numbered: 'true', NumberType: 'NUMBER_TYPE_NUMBER_DOT', ListLevel: '0' });
    assert.ok(joined.getAttribute('ListId'), 'the joined paragraph keeps its ListId');
    assert.equal(attrs(result, 'OLAYLAR').bold, 'true');
    assert.deepEqual(attrs(result, BODY), { family: 'Times New Roman', size: '10', italic: 'true' });
    assert.equal(paragraphOf(result, 'Sonra').getAttribute('Numbered'), null);
    assert.deepEqual(codes(result.parsed), ['joinedParagraphs']);
    // The heading names the places after it, with its joined text
    const later = await convertBody(
        p(r('OLAYLAR'), '<w:pStyle w:val="Heading1"/>' + SEPARATOR) + p(r(BODY)) + p(r('Alt simge', '<w:vertAlign w:val="subscript"/>')),
        { styles: HEADING_STYLE, numbering: NUMBERING });
    assert.deepEqual(occurrences(later.parsed, 'subscript'), [{ example: 'Alt simge',
        location: { kind: 'paragraph', paragraph: 2, heading: 'OLAYLAR Davacı ile davalı arasında kira…' } }]);
});

test('a mark formatted as hidden (w:vanish without w:specVanish) joins the same way', async () => {
    const result = await convertBody(p(r('A:'), HIDDEN) + p(r(' metin')));
    assert.deepEqual(paragraphs(result), ['A: metin']);
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'joinedParagraphs', count: 1, examples: ['A: metin'] }]);
});

test('inside a table cell, the paragraphs of the cell are joined and located at the cell', async () => {
    const result = await convertBody(tbl([p(r(HEADING), SEPARATOR) + p(r(BODY)), p(r('ikinci hücre'))]));
    assert.deepEqual(paragraphs(result, 'cell'), [HEADING + BODY, 'ikinci hücre']);
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [
        { example: JOINED, location: { kind: 'cell', table: 1, row: 1, cell: 1 } }
    ]);
});

test('three paragraphs chained by two hidden marks become one, reported once', async () => {
    const result = await convertBody(p(r('Bir'), SEPARATOR) + p(r(' iki'), HIDDEN) + p(r(' üç')) + p(r('Dört')));
    assert.deepEqual(paragraphs(result), ['Bir iki üç', 'Dört']);
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [{ example: 'Bir iki üç', location: { kind: 'paragraph', paragraph: 1 } }]);
    // The paragraph after the chain is the second body paragraph
    const after = await convertBody(p(r('Bir'), SEPARATOR) + p(r(' iki'), HIDDEN) + p(r(' üç')) + p(r('Dört', '<w:vertAlign w:val="subscript"/>')));
    assert.deepEqual(occurrences(after.parsed, 'subscript'), [{ example: 'Dört', location: { kind: 'paragraph', paragraph: 2 } }]);
});

test('the joined paragraph keeps the first paragraph\'s layout and space before, and the last one\'s space after', async () => {
    const result = await convertBody(
        p(r('Başlık:'), '<w:spacing w:before="240" w:after="0"/><w:ind w:left="720"/><w:jc w:val="center"/>' + SEPARATOR) +
        p(r(' metin'), '<w:spacing w:before="0" w:after="120"/><w:ind w:left="0"/><w:jc w:val="both"/>'));
    const [joined] = [...result.doc.querySelectorAll('elements paragraph')];
    assert.deepEqual(paragraphAttrs(joined, ['Alignment', 'LeftIndent', 'SpaceAbove', 'SpaceBelow']),
        { Alignment: '1', LeftIndent: '36.0', SpaceAbove: '12.0', SpaceBelow: '6.0' });
    assert.deepEqual(codes(result.parsed), ['joinedParagraphs']);
});

test('a hidden mark with nothing to join stays as it is: the last paragraph of its container, before a table, or ending a section', async () => {
    // The end of the body
    const last = await convertBody(p(r('Önce')) + p(r('Son'), SEPARATOR));
    assert.deepEqual(paragraphs(last), ['Önce', 'Son']);
    assert.deepEqual(codes(last.parsed), []);

    // A table follows
    const table = await convertBody(p(r('Tablodan önce'), SEPARATOR) + tbl([p(r('hücre'))]) + p(r('sonra')));
    assert.deepEqual(paragraphs(table), ['Tablodan önce', 'hücre', 'sonra']);
    assert.deepEqual(codes(table.parsed), []);

    // The last paragraph of a cell: the paragraph after the table is in another container
    const cell = await convertBody(tbl([p(r('ilk')) + p(r('hücre sonu'), SEPARATOR)]) + p(r('dışarıda')));
    assert.deepEqual(paragraphs(cell), ['ilk', 'hücre sonu', 'dışarıda']);
    assert.deepEqual(codes(cell.parsed), []);

    // A paragraph that ends a section isn't joined across the section break
    const section = await convertBody(p(r('Bölüm sonu'), '<w:rPr><w:vanish/><w:specVanish/></w:rPr><w:sectPr/>') + p(r('Yeni bölüm')));
    assert.deepEqual(paragraphs(section), ['Bölüm sonu', 'Yeni bölüm']);
    assert.ok(!codes(section.parsed).includes('joinedParagraphs'));
});

test('w:vanish w:val="0" on the mark doesn\'t join, nor does a style\'s hidden mark turned off on the paragraph', async () => {
    const off = await convertBody(p(r('Bir'), mark('<w:vanish w:val="0"/>')) + p(r('İki')) +
        p(r('Üç'), mark('<w:vanish w:val="false"/>')) + p(r('Dört')));
    assert.deepEqual(paragraphs(off), ['Bir', 'İki', 'Üç', 'Dört']);
    assert.deepEqual(codes(off.parsed), []);

    // The style hides its marks; its runs show themselves
    const styles = NORMAL + '<w:style w:type="paragraph" w:styleId="RunIn"><w:name w:val="RunIn"/><w:basedOn w:val="Normal"/>' +
        '<w:rPr><w:vanish/></w:rPr></w:style>';
    const shown = '<w:vanish w:val="0"/>';
    const overridden = await convertBody(p(r('Bir', shown), '<w:pStyle w:val="RunIn"/>' + mark(shown)) + p(r('İki')), { styles });
    assert.deepEqual(paragraphs(overridden), ['Bir', 'İki']);
    assert.deepEqual(codes(overridden.parsed), []);
});

test('a hidden mark set in the paragraph style\'s w:rPr joins like one set on the paragraph', async () => {
    const styles = NORMAL + '<w:style w:type="paragraph" w:styleId="RunIn"><w:name w:val="RunIn"/><w:basedOn w:val="Normal"/>' +
        '<w:rPr><w:vanish/></w:rPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="RunIn2"><w:name w:val="RunIn2"/><w:basedOn w:val="RunIn"/></w:style>';
    const shown = '<w:vanish w:val="0"/>';
    const result = await convertBody(p(r('Bir:', shown), '<w:pStyle w:val="RunIn2"/>') + p(r(' iki')) + p(r('Üç')), { styles });
    assert.deepEqual(paragraphs(result), ['Bir: iki', 'Üç']);
    assert.deepEqual(codes(result.parsed), ['joinedParagraphs']);
});

test('a paragraph whose text and mark are all hidden leaves nothing behind, and only hiddenText is reported', async () => {
    const result = await convertBody(p(r('A')) + p(r('gizli', '<w:vanish/>'), HIDDEN) + p(r('B')));
    assert.deepEqual(paragraphs(result), ['A', 'B']);
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'hiddenText', count: 1, examples: ['gizli'] }]);
    // An empty one with a hidden mark adds nothing either; B keeps its own layout
    const empty = await convertBody(p(r('A')) + p('', '<w:jc w:val="center"/>' + HIDDEN) + p(r('B')));
    assert.deepEqual(paragraphs(empty), ['A', 'B']);
    assert.equal(paragraphOf(empty, 'B').getAttribute('Alignment'), '0');
    assert.deepEqual(codes(empty.parsed), []);
});

test('a style separator meets a drop cap: the drop cap\'s paragraph joins the one after it, with no text lost or repeated', async () => {
    const DROP_CAP = '<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>';
    // The paragraph the drop cap joins ends with a style separator
    const capFirst = await convertBody(p(r('D', '<w:sz w:val="80"/>'), DROP_CAP) + p(r('AVA:'), SEPARATOR) + p(r(' metin')) + p(r('Son')));
    assert.deepEqual(paragraphs(capFirst), ['DAVA: metin', 'Son']);
    assert.deepEqual(codes(capFirst.parsed), ['dropCaps', 'joinedParagraphs']);
    assert.deepEqual(occurrences(capFirst.parsed, 'joinedParagraphs'), [{ example: 'DAVA: metin', location: { kind: 'paragraph', paragraph: 1 } }]);

    // A style separator before a drop cap: the drop cap and its paragraph are joined to the run-in heading
    const capAfter = await convertBody(p(r('Giriş:'), SEPARATOR) + p(r('D', '<w:sz w:val="80"/>'), DROP_CAP) + p(r('ava')) + p(r('Son')));
    assert.deepEqual(paragraphs(capAfter), ['Giriş:Dava', 'Son']);
    assert.deepEqual(codes(capAfter.parsed), ['dropCaps', 'joinedParagraphs']);
});

test('a style separator meets a deleted paragraph mark: an emptied paragraph between doesn\'t stop the join', async () => {
    const DELETED = '<w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>';
    const deletedRun = text => `<w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
    // The paragraph after the separator is removed by Accept All: the heading joins the one after it
    const removed = await convertBody(p(r(HEADING), SEPARATOR) + p(deletedRun('silinen'), DELETED) + p(r(BODY)) + p(r('Son')));
    assert.deepEqual(paragraphs(removed), [HEADING + BODY, 'Son']);
    assert.deepEqual(occurrences(removed.parsed, 'joinedParagraphs'),
        [{ example: JOINED, location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.deepEqual(codes(removed.parsed), ['trackedChanges', 'joinedParagraphs']);

    // A paragraph with a deleted mark and text left is joined like any other, and to the one after it
    const kept = await convertBody(p(r(HEADING), SEPARATOR) + p(r(' kalan'), DELETED) + p(r('Son')));
    assert.deepEqual(paragraphs(kept), [HEADING + ' kalanSon']);

    // A deleted, emptied paragraph with a hidden mark is removed as before
    const both = await convertBody(p(r('Önce')) + p(deletedRun('silinen'), '<w:rPr><w:vanish/><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>') + p(r('Sonra')));
    assert.deepEqual(paragraphs(both), ['Önce', 'Sonra']);
    assert.ok(!codes(both.parsed).includes('joinedParagraphs'));
});

test('in a text box, the paragraphs of the text box are joined', async () => {
    const textBox = inner => '<w:r><w:pict><v:shape style="width:200pt;height:50pt"><v:textbox><w:txbxContent>' +
        `${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const result = await convertBody(p(r('Çapa') + textBox(p(r('Kutu:'), SEPARATOR) + p(r(' içerik')))) + p(r('Sonra')));
    assert.deepEqual(paragraphs(result), ['Çapa', 'Kutu: içerik', 'Sonra']);
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [{ example: 'Kutu: içerik', location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('in the header and in a footnote, the paragraphs are joined too', async () => {
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Büro:'), SEPARATOR) + p(r(' Ad Soyad')) + p(r('Adres')) };
    const footnoteRef = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(p(r('Metin') + footnoteRef), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [header],
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Karar:'), SEPARATOR) + p(r(' kesinleşmiştir.')) + p(r('Ek')) }
    });
    assert.deepEqual(paragraphs(result, 'header'), ['Büro: Ad Soyad', 'Adres']);
    assert.equal(result.parsed.footnotes[1], 'Karar: kesinleşmiştir. Ek');
    const all = paragraphs(result);
    assert.ok(all.includes('1. Karar: kesinleşmiştir.'), JSON.stringify(all));
    assert.ok(all.includes('Ek'), JSON.stringify(all));
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [
        { example: 'Büro: Ad Soyad', location: { kind: 'header' } },
        { example: 'Karar: kesinleşmiştir.', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }
    ]);
});

test('a footnote paragraph whose text and mark are hidden leaves nothing behind', async () => {
    const footnoteRef = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(p(r('Metin') + footnoteRef), {
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Bir')) + p(r('gizli', '<w:vanish/>'), HIDDEN) + p(r('İki')) }
    });
    const all = paragraphs(result);
    assert.deepEqual(all.slice(all.indexOf('1. Bir')), ['1. Bir', 'İki']);
    assert.ok(!codes(result.parsed).includes('joinedParagraphs'));
});

test('a chain of hidden marks in the footer and in a footnote is reported once each', async () => {
    const footer = { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1',
        inner: p(r('Bir'), SEPARATOR) + p(r(' iki'), HIDDEN) + p(r(' üç')) };
    const footnoteRef = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(p(r('Metin') + footnoteRef), {
        sectPr: '<w:footerReference w:type="default" r:id="rIdFooter1"/>',
        parts: [footer],
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Dört'), SEPARATOR) + p(r(' beş'), HIDDEN) + p(r(' altı')) }
    });
    assert.deepEqual(paragraphs(result, 'footer'), ['Bir iki üç']);
    assert.ok(paragraphs(result).includes('1. Dört beş altı'));
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [
        { example: 'Bir iki üç', location: { kind: 'footer' } },
        { example: 'Dört beş altı', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }
    ]);
});

test('a space shown by a paragraph in a chain is kept, in the body, the header and a footnote', async () => {
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('A'), SEPARATOR) + p(r(' '), HIDDEN) + p(r('B')) };
    const footnoteRef = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(p(r('C'), SEPARATOR) + p(r(' '), HIDDEN) + p(r('D')) + p(r('Metin') + footnoteRef), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [header],
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' E'), SEPARATOR) + p(r(' '), HIDDEN) + p(r('F')) }
    });
    assert.deepEqual(paragraphs(result, 'header'), ['A B']);
    const all = paragraphs(result);
    assert.ok(all.includes('C D'), JSON.stringify(all));
    assert.ok(all.includes('1. E F'), JSON.stringify(all));
    assert.equal(result.parsed.footnotes[1], 'E F');
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs').map(o => o.example), ['A B', 'C D', 'E F']);
});

test('a long chain of hidden marks is joined without running out of stack', async () => {
    const count = 12000;
    const chain = p(r('Başlık:'), SEPARATOR) + p('', HIDDEN).repeat(count) + p(r(' metin')) + p(r('Son'));
    const result = await convertBody(chain);
    assert.deepEqual(paragraphs(result), ['Başlık: metin', 'Son']);
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs'), [{ example: 'Başlık: metin', location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('bookmarks, comment ranges and proofing marks between the two paragraphs don\'t stop the join', async () => {
    const markers = '<w:bookmarkStart w:id="0" w:name="_Toc1"/><w:commentRangeStart w:id="1"/><w:proofErr w:type="spellStart"/>';
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Büro:'), SEPARATOR) + markers + p(r(' Ad Soyad')) };
    const footnoteRef = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(
        p(r(HEADING), SEPARATOR) + markers + p(r(BODY)) + '<w:bookmarkEnd w:id="0"/>' +
        tbl([p(r('Hücre:'), SEPARATOR) + markers + p(r(' metin'))]) +
        p(r('Metin') + footnoteRef), {
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [header],
            footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Karar:'), SEPARATOR) + markers + p(r(' kesin.')) }
        });
    assert.deepEqual(paragraphs(result, 'header'), ['Büro: Ad Soyad']);
    assert.deepEqual(paragraphs(result, 'cell'), ['Hücre: metin']);
    const all = paragraphs(result);
    assert.ok(all.includes(HEADING + BODY), JSON.stringify(all));
    assert.ok(all.includes('1. Karar: kesin.'), JSON.stringify(all));
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs').map(o => o.example), ['Büro: Ad Soyad', JOINED, 'Hücre: metin', 'Karar: kesin.']);
});

test('a custom XML wrapper\'s properties (w:customXmlPr) around the next paragraph don\'t stop the join', async () => {
    const wrapped = inner => `<w:customXml w:uri="urn:test" w:element="metin"><w:customXmlPr><w:attr w:name="id" w:val="1"/></w:customXmlPr>${inner}</w:customXml>`;
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Büro:'), SEPARATOR) + wrapped(p(r(' Ad Soyad'))) };
    const footnoteRef = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const result = await convertBody(p(r('Başlık:'), SEPARATOR) + wrapped(p(r(' metin'))) + p(r('Metin') + footnoteRef), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [header],
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r(' Karar:'), SEPARATOR) + wrapped(p(r(' kesin.'))) }
    });
    assert.deepEqual(paragraphs(result, 'header'), ['Büro: Ad Soyad']);
    const all = paragraphs(result);
    assert.ok(all.includes('Başlık: metin'), JSON.stringify(all));
    assert.ok(all.includes('1. Karar: kesin.'), JSON.stringify(all));
    assert.deepEqual(occurrences(result.parsed, 'joinedParagraphs').map(o => o.example), ['Büro: Ad Soyad', 'Başlık: metin', 'Karar: kesin.']);
});

test('a paragraph whose mark is a tracked deletion still counts as a body paragraph of its own when the join takes it in or looks through it', async () => {
    const DELETED = '<w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>';
    const deletedRun = text => `<w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
    const SUB = '<w:vertAlign w:val="subscript"/>';
    // Left out: the heading is paragraph 1, the removed one 2, and the paragraph after the joined text 3
    const removed = await convertBody(p(r(HEADING), SEPARATOR) + p(deletedRun('silinen'), DELETED) + p(r(BODY)) + p(r('Son', SUB)));
    assert.deepEqual(paragraphs(removed), [HEADING + BODY, 'Son']);
    assert.deepEqual(occurrences(removed.parsed, 'joinedParagraphs'), [{ example: JOINED, location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.deepEqual(occurrences(removed.parsed, 'trackedChanges'), [{ example: '', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.deepEqual(occurrences(removed.parsed, 'subscript'), [{ example: 'Son', location: { kind: 'paragraph', paragraph: 3 } }]);

    // Taken in: its text and the next paragraph's are joined, from paragraph 2 on
    const kept = await convertBody(p(r(HEADING), SEPARATOR) + p(r(' kalan'), DELETED) + p(r(' yazı')) + p(r('Son', SUB)));
    assert.deepEqual(paragraphs(kept), [HEADING + ' kalan yazı', 'Son']);
    assert.deepEqual(occurrences(kept.parsed, 'joinedParagraphs'), [{ example: '1. OLAYLAR: kalan yazı', location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.deepEqual(occurrences(kept.parsed, 'trackedChanges'), [{ example: 'kalan yazı', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.deepEqual(occurrences(kept.parsed, 'subscript'), [{ example: 'Son', location: { kind: 'paragraph', paragraph: 4 } }]);
});
