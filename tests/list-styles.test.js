const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Lists that take their levels from a list style (Home › Multilevel List › List Styles, or Define New
// List Style). The list's w:abstractNum has no w:lvl, only w:numStyleLink naming a numbering style;
// that style's w:pPr/w:numPr/w:numId is a list whose abstract numbering, the one with the matching
// w:styleLink, holds the levels (ECMA-376 Part 1, 17.9.21 and 17.9.27). A link that can't be
// resolved is written as before (the numId guess) and reported as a listMarkers conversion note.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const numPr = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (text, numId, ilvl = 0) => p(r(text), numPr(numId, ilvl));

const lvl = (ilvl, numFmt, lvlText, { start = 1, font = '' } = {}) =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${start}"/><w:numFmt w:val="${numFmt}"/>` +
    `<w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/>` +
    (font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : '') + '</w:lvl>';
/** The abstract numbering that holds the list style's levels (w:styleLink) */
const styleAbstract = (id, style, levels) =>
    `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/><w:styleLink w:val="${style}"/>${levels}</w:abstractNum>`;
/** An abstract numbering that takes its levels from a list style (w:numStyleLink), as Word writes it */
const linkAbstract = (id, style) =>
    `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="${style}"/></w:abstractNum>`;
const num = (numId, abstractNumId, overrides = '') =>
    `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/>${overrides}</w:num>`;
/** A numbering style naming its list (w:pPr/w:numPr/w:numId) */
const listStyle = (id, numId) =>
    `<w:style w:type="numbering" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/>` +
    (numId === null ? '' : `<w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr></w:pPr>`) + '</w:style>';

const DECIMAL_LETTER = lvl(0, 'decimal', '%1.') + lvl(1, 'lowerLetter', '%2)');

/**
 * A document whose list numId uses list style LS: abstract 0 holds LS's levels and list 1 is LS's
 * own list; abstract 1 links to LS and list numId uses it
 */
const viaStyle = (numId, { levels = DECIMAL_LETTER, overrides = '' } = {}) => ({
    numbering: styleAbstract(0, 'LS', levels) + linkAbstract(1, 'LS') + num(1, 0) + num(numId, 1, overrides),
    styles: listStyle('LS', 1)
});

/** The <paragraph> holding this text */
const paragraphOf = (doc, content, text) => {
    const el = [...doc.querySelectorAll('content')].find(c => textOf(c, content) === text);
    assert.ok(el, `content ${text}`);
    return el.closest('paragraph');
};
const listAttributes = paragraph => Object.fromEntries(['Numbered', 'NumberType', 'Bulleted', 'BulletType', 'ListLevel']
    .filter(name => paragraph.hasAttribute(name)).map(name => [name, paragraph.getAttribute(name)]));

const THREE = item('bir', 4) + item('alt', 4, 1) + item('iki', 4);

test('the issue\'s reproduction: a list style\'s decimal and letter levels are numbered, with no note', async () => {
    for (const numId of [4, 5]) {
        const body = item('bir', numId) + item('alt', numId, 1) + item('iki', numId);
        const { doc, content, parsed } = await convertBody(body, viaStyle(numId));
        for (const text of ['bir', 'iki']) {
            assert.deepEqual(listAttributes(paragraphOf(doc, content, text)),
                { Numbered: 'true', NumberType: 'NUMBER_TYPE_NUMBER_DOT', ListLevel: '0' }, `${numId} ${text}`);
        }
        assert.deepEqual(listAttributes(paragraphOf(doc, content, 'alt')),
            { Numbered: 'true', NumberType: 'NUMBER_TYPE_CHAR_SMALL_PARENTHESIS', ListLevel: '1' }, `${numId} alt`);
        assert.deepEqual(findingSummaries(parsed.findings), [], `${numId}`);
    }
});

test('a bullet level reached through a list style gets the BulletType its character maps to', async () => {
    const levels = lvl(0, 'bullet', '', { font: 'Wingdings' }) + lvl(1, 'bullet', '-');
    const { doc, content, parsed } = await convertBody(item('kare', 3) + item('tire', 3, 1), viaStyle(3, { levels }));
    assert.deepEqual(listAttributes(paragraphOf(doc, content, 'kare')),
        { Bulleted: 'true', BulletType: 'BULLET_TYPE_RECTANGLE', ListLevel: '0' });
    assert.deepEqual(listAttributes(paragraphOf(doc, content, 'tire')),
        { Bulleted: 'true', BulletType: 'BULLET_TYPE_ELLIPSE', ListLevel: '1' });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'listMarkers', count: 1, examples: ['tire'] }]);
});

test('resolved levels follow the listMarkers rules: other level text and other starts are reported', async () => {
    const levels = lvl(0, 'decimal', 'MADDE %1:') + lvl(1, 'decimal', '%2.', { start: 4 });
    const { doc, content, parsed } = await convertBody(item('madde', 2) + item('dört', 2, 1), viaStyle(2, { levels }));
    assert.equal(paragraphOf(doc, content, 'madde').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.equal(paragraphOf(doc, content, 'dört').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'listMarkers', count: 2, examples: ['madde', 'dört'] }]);
});

test('the list\'s own w:lvlOverride applies on top of the list style\'s levels', async () => {
    const restart = '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride>';
    const restarted = await convertBody(item('üç', 6), viaStyle(6, { overrides: restart }));
    assert.equal(paragraphOf(restarted.doc, restarted.content, 'üç').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.deepEqual(findingSummaries(restarted.parsed.findings), [{ code: 'listMarkers', count: 1, examples: ['üç'] }]);

    const replace = `<w:lvlOverride w:ilvl="1">${lvl(1, 'upperRoman', '%2.')}</w:lvlOverride>`;
    const replaced = await convertBody(item('bir', 6) + item('roma', 6, 1), viaStyle(6, { overrides: replace }));
    assert.equal(paragraphOf(replaced.doc, replaced.content, 'bir').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.equal(paragraphOf(replaced.doc, replaced.content, 'roma').getAttribute('NumberType'), 'NUMBER_TYPE_ROMAN_BIG_DOT');
    assert.deepEqual(findingSummaries(replaced.parsed.findings), []);
});

test('a link that can\'t be resolved is written as before and reported, without throwing or hanging', async () => {
    const cases = {
        'a missing style': { numbering: linkAbstract(1, 'Yok') + num(4, 1), styles: '' },
        'no styles part': { numbering: linkAbstract(1, 'LS') + num(4, 1) },
        'a style without w:numId': { numbering: linkAbstract(1, 'LS') + num(4, 1), styles: listStyle('LS', null) },
        'a style naming a missing list': { numbering: linkAbstract(1, 'LS') + num(4, 1), styles: listStyle('LS', 9) },
        'a self-referencing style': { numbering: linkAbstract(1, 'LS') + num(4, 1), styles: listStyle('LS', 4) },
        'a cycle of two styles': {
            numbering: linkAbstract(1, 'A') + linkAbstract(2, 'B') + num(4, 1) + num(5, 2),
            styles: listStyle('A', 5) + listStyle('B', 4)
        }
    };
    for (const [name, options] of Object.entries(cases)) {
        const { doc, content, parsed } = await convertBody(THREE, options);
        for (const text of ['bir', 'alt', 'iki']) {
            // The numId guess: an even numId is a bullet
            assert.equal(paragraphOf(doc, content, text).getAttribute('BulletType'), 'BULLET_TYPE_ELLIPSE', `${name} ${text}`);
        }
        assert.deepEqual(findingSummaries(parsed.findings),
            [{ code: 'listMarkers', count: 3, examples: ['bir', 'alt', 'iki'] }], name);
    }
});

test('a chain of list styles is followed to the levels', async () => {
    // A links to B's list, whose abstract numbering links again, to LS, which has the levels
    const { doc, content, parsed } = await convertBody(item('bir', 4), {
        numbering: styleAbstract(0, 'LS', DECIMAL_LETTER) + linkAbstract(1, 'A') + linkAbstract(2, 'LS') +
            num(1, 0) + num(2, 2) + num(4, 1),
        styles: listStyle('LS', 1) + listStyle('A', 2)
    });
    assert.equal(paragraphOf(doc, content, 'bir').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('an unresolved link whose level the list overrides is written from the override, with no note', async () => {
    const override = `<w:lvlOverride w:ilvl="0">${lvl(0, 'decimal', '%1.')}</w:lvlOverride>`;
    const { doc, content, parsed } = await convertBody(item('bir', 4), { numbering: linkAbstract(1, 'Yok') + num(4, 1, override), styles: '' });
    assert.equal(paragraphOf(doc, content, 'bir').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('lists missing from numbering.xml, or with no numbering part, are written unnumbered and give no note', async () => {
    for (const options of [{}, { numbering: '' }, { numbering: linkAbstract(1, 'LS') + num(7, 1), styles: listStyle('LS', 1) }]) {
        const { doc, content, parsed } = await convertBody(item('bir', 4) + item('iki', 5), options);
        for (const text of ['bir', 'iki']) {
            const paragraph = paragraphOf(doc, content, text);
            assert.deepEqual(listAttributes(paragraph), {}, `${JSON.stringify(options)} ${text}`);
            assert.equal(paragraph.hasAttribute('ListId'), false);
        }
        assert.deepEqual(findingSummaries(parsed.findings), []);
    }
});
