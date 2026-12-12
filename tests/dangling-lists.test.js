const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// A paragraph's w:numPr (its own or its paragraph style's) whose w:numId has no w:num in a readable
// numbering.xml, or a package with no numbering part, names no list: Word and LibreOffice draw no
// marker, so the paragraph is written as a plain paragraph, with no list attributes and no note.
// A w:num whose w:abstractNumId names no w:abstractNum, a level the list doesn't define and an
// unreadable numbering.xml keep the numId guess (an even numId is a bullet, an odd one a number)
// and are reported as listMarkers.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const numPr = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (text, numId, ilvl = 0) => p(r(text), numPr(numId, ilvl));
const styled = (styleId, text) => p(r(text), `<w:pStyle w:val="${styleId}"/>`);
const listStyle = (id, numId, ilvl = 0) =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:pPr>${numPr(numId, ilvl)}</w:pPr></w:style>`;
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>' +
    `<w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;

const lvl = (ilvl, numFmt, lvlText) =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${lvlText}"/></w:lvl>`;
const abstractNum = (id, levels) => `<w:abstractNum w:abstractNumId="${id}">${levels}</w:abstractNum>`;
const num = (numId, abstractNumId) => `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/></w:num>`;
/** List 1 is a defined decimal list with only level 0; list 3's abstract numbering doesn't exist */
const NUMBERING = abstractNum(0, lvl(0, 'decimal', '%1.')) + num(1, 0) + num(3, 7);

const LIST_ATTRIBUTES = ['Numbered', 'NumberType', 'Bulleted', 'BulletType', 'ListLevel', 'ListId'];

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const occurrences = (parsed, code) => (plain(parsed.findings).find(f => f.code === code) || { occurrences: [] }).occurrences;

/** The <paragraph> holding this text */
const paragraphOf = (doc, content, text) => {
    const el = [...doc.querySelectorAll('content')].find(c => textOf(c, content) === text);
    assert.ok(el, `content ${text}`);
    return el.closest('paragraph');
};
const listAttributes = paragraph => Object.fromEntries(LIST_ATTRIBUTES
    .filter(name => paragraph.hasAttribute(name)).map(name => [name, paragraph.getAttribute(name)]));
const attributes = element => Object.fromEntries([...element.attributes].map(a => [a.name, a.value]));

/** The same texts in the body, in a table cell and through a paragraph style naming the same list */
const contexts = (numId, ilvl = 0) => ({
    body: item('Gövde', numId, ilvl),
    cell: tbl(item('Hücre', numId, ilvl)),
    style: styled('Liste', 'Stil')
});
const convertIn = (numId, ilvl, options) => convertBody(Object.values(contexts(numId, ilvl)).join(''),
    { ...options, styles: listStyle('Liste', numId, ilvl) });

test('a numId with no w:num in numbering.xml is written unnumbered, with no note, in the body, a table cell and through a style', async () => {
    for (const numId of [9, 4]) {
        const { doc, content, parsed } = await convertIn(numId, 0, { numbering: NUMBERING });
        for (const text of ['Gövde', 'Hücre', 'Stil']) {
            assert.deepEqual(listAttributes(paragraphOf(doc, content, text)), {}, `${numId} ${text}`);
        }
        assert.deepEqual(occurrences(parsed, 'listMarkers'), [], `${numId}`);
    }
});

test('with no numbering part, list paragraphs are written unnumbered, with no note', async () => {
    for (const numId of [1, 2]) {
        const { doc, content, parsed } = await convertIn(numId, 0, {});
        for (const text of ['Gövde', 'Hücre', 'Stil']) {
            assert.deepEqual(listAttributes(paragraphOf(doc, content, text)), {}, `${numId} ${text}`);
        }
        assert.deepEqual(occurrences(parsed, 'listMarkers'), [], `${numId}`);
    }
});

test('a paragraph whose list doesn\'t exist keeps its text, run formatting, alignment, indents, spacing and tab stops', async () => {
    const pPr = '<w:tabs><w:tab w:val="left" w:pos="2880"/></w:tabs><w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>' +
        '<w:ind w:left="720" w:hanging="360"/><w:jc w:val="center"/>';
    const runs = r('Kalın', '<w:b/>') + '<w:r><w:tab/></w:r>' + r(' metin', '<w:i/><w:sz w:val="28"/>');
    for (const options of [{}, { numbering: NUMBERING }]) {
        const listed = await convertBody(p(runs, numPr(9) + pPr), options);
        const unlisted = await convertBody(p(runs, pPr), options);
        assert.equal(listed.content, unlisted.content);
        const [listedParagraph, unlistedParagraph] = [listed, unlisted].map(({ doc }) => doc.querySelector('elements paragraph'));
        assert.deepEqual(attributes(listedParagraph), attributes(unlistedParagraph), JSON.stringify(options));
        assert.equal(attributes(listedParagraph).Alignment, '1');
        assert.deepEqual([...listedParagraph.children].map(attributes), [...unlistedParagraph.children].map(attributes));
    }
});

test('a w:num whose abstract numbering doesn\'t exist, and a level the list doesn\'t define, keep the numId guess and are reported', async () => {
    // List 3 has no abstract numbering (odd: a number); list 1 defines only level 0, not level 3
    for (const [numId, ilvl] of [[3, 0], [1, 3]]) {
        const { doc, content, parsed } = await convertIn(numId, ilvl, { numbering: NUMBERING });
        for (const text of ['Gövde', 'Hücre', 'Stil']) {
            assert.deepEqual(listAttributes(paragraphOf(doc, content, text)), {
                Numbered: 'true', NumberType: 'NUMBER_TYPE_NUMBER_TRE', ListLevel: String(ilvl), ListId: String(numId)
            }, `${numId}/${ilvl} ${text}`);
        }
        const found = occurrences(parsed, 'listMarkers');
        assert.deepEqual(found.map(o => o.example), ['Gövde', 'Hücre', 'Stil'], `${numId}/${ilvl}`);
        assert.deepEqual(found.find(o => o.example === 'Hücre').location, { kind: 'cell', table: 1, row: 1, cell: 1 });
    }

    // An even numId whose abstract numbering doesn't exist is a guessed bullet
    const { doc, content, parsed } = await convertBody(item('Madde', 4), { numbering: num(4, 7) });
    assert.deepEqual(listAttributes(paragraphOf(doc, content, 'Madde')),
        { Bulleted: 'true', BulletType: 'BULLET_TYPE_ELLIPSE', ListLevel: '0', ListId: '4' });
    assert.deepEqual(occurrences(parsed, 'listMarkers').map(o => o.example), ['Madde']);
});

test('numId 0 still switches numbering off, also with no numbering part, and defined lists are unchanged', async () => {
    for (const options of [{}, { numbering: NUMBERING }]) {
        const { doc, content, parsed } = await convertBody(item('Kapalı', 0) + item('Tanımlı', 1), options);
        assert.deepEqual(listAttributes(paragraphOf(doc, content, 'Kapalı')), {});
        assert.deepEqual(occurrences(parsed, 'listMarkers'), []);
        if (options.numbering) {
            assert.deepEqual(listAttributes(paragraphOf(doc, content, 'Tanımlı')),
                { Numbered: 'true', NumberType: 'NUMBER_TYPE_NUMBER_DOT', ListLevel: '0', ListId: '1' });
        }
    }
});
