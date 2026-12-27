const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Word keeps a list's count on its abstract numbering (w:abstractNum), not on the list (w:num):
// lists that use one abstract numbering continue one another's numbers, unless a w:lvlOverride
// restarts level 0. Documents pasted together from several files, python-docx, templating and
// mail-merge tools add a w:num per list block this way. Each count is written as one UDF list
// group (ListId), whose id is the numId of its first paragraph. LibreOffice 26.2 numbers the
// probe below 1. 2. / 3. 4. / 1. 2. / 3. / 1. 2.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const numPr = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (text, numId, ilvl = 0) => p(r(text), numPr(numId, ilvl));
const plain = text => p(r(text));
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>' +
    `<w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;

const lvl = (ilvl, numFmt = 'decimal', lvlText = `%${ilvl + 1}.`) =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${lvlText}"/></w:lvl>`;
const DECIMAL_LETTER = lvl(0) + lvl(1, 'lowerLetter');
const abstract = (id, levels = DECIMAL_LETTER) =>
    `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>`;
const num = (numId, abstractNumId, overrides = '') =>
    `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/>${overrides}</w:num>`;
const startOverride = (ilvl, value = 1) =>
    `<w:lvlOverride w:ilvl="${ilvl}"><w:startOverride w:val="${value}"/></w:lvlOverride>`;

/** The <paragraph> holding this text */
const paragraphOf = (doc, content, text) => {
    const el = [...doc.querySelectorAll('content')].find(c => textOf(c, content) === text);
    assert.ok(el, `content ${text}`);
    return el.closest('paragraph');
};
/** The ListId of each paragraph, by its text */
const listIds = ({ doc, content }, texts) =>
    Object.fromEntries(texts.map(text => [text, paragraphOf(doc, content, text).getAttribute('ListId')]));

// The issue's probe: abstract 10 is used by lists 1 and 2, list 3 restarts it at level 0, and
// list 4 uses abstract 20
const PROBE_NUMBERING = abstract(10) + abstract(20) + num(1, 10) + num(2, 10) + num(3, 10, startOverride(0)) + num(4, 20);
const PROBE = item('A-one', 1) + item('A-two', 1) + plain('x') + item('B-three', 2) + item('B-four', 2) + plain('x') +
    item('C-restart', 3) + item('C-next', 3) + plain('x') + item('A-again', 1) + plain('x') +
    item('D-sep', 4) + item('D2', 4);

test('the issue\'s probe: lists of one abstract numbering share a ListId, a level-0 restart starts a new one', async () => {
    const result = await convertBody(PROBE, { numbering: PROBE_NUMBERING });
    assert.deepEqual(listIds(result, ['A-one', 'A-two', 'B-three', 'B-four', 'C-restart', 'C-next', 'A-again', 'D-sep', 'D2']), {
        'A-one': '1', 'A-two': '1', 'B-three': '1', 'B-four': '1',
        'C-restart': '3', 'C-next': '3', 'A-again': '3',
        'D-sep': '4', 'D2': '4'
    });
    for (const text of ['A-one', 'B-four', 'C-restart', 'A-again', 'D2']) {
        const paragraph = paragraphOf(result.doc, result.content, text);
        assert.equal(paragraph.getAttribute('Numbered'), 'true', text);
        assert.equal(paragraph.getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT', text);
        assert.equal(paragraph.getAttribute('ListLevel'), '0', text);
    }
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('lists that each have their own abstract numbering keep their numId as ListId', async () => {
    const result = await convertBody(item('bir', 1) + item('alt', 1, 1) + plain('x') + item('iki', 2) + item('üç', 7), {
        numbering: abstract(0) + abstract(1) + abstract(2) + num(1, 0) + num(2, 1) + num(7, 2)
    });
    assert.deepEqual(listIds(result, ['bir', 'alt', 'iki', 'üç']), { bir: '1', alt: '1', iki: '2', üç: '7' });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a restarting list used before any other list of its abstract numbering keeps one group', async () => {
    // List 3 restarts at level 0 but comes first: list 1 continues it (LibreOffice: 1. 2. / 3. / 4.)
    const first = await convertBody(item('R1', 3) + item('R2', 3) + plain('x') + item('N3', 1) + plain('x') + item('R4', 3), {
        numbering: abstract(10) + num(1, 10) + num(3, 10, startOverride(0))
    });
    assert.deepEqual(listIds(first, ['R1', 'R2', 'N3', 'R4']), { R1: '3', R2: '3', N3: '3', R4: '3' });
    assert.deepEqual(findingSummaries(first.parsed.findings), []);

    // Paragraphs of the abstract numbering before the restarting list's first one stay in the earlier group
    const later = await convertBody(item('E1', 1) + item('E2', 2) + item('R1', 3) + item('E3', 2), {
        numbering: abstract(10) + num(1, 10) + num(2, 10) + num(3, 10, startOverride(0))
    });
    assert.deepEqual(listIds(later, ['E1', 'E2', 'R1', 'E3']), { E1: '1', E2: '1', R1: '3', E3: '3' });
});

test('a paragraph Word\'s Accept All removes doesn\'t restart or start a group', async () => {
    // A deleted item of restarting list 3: its paragraph mark and text are tracked deletions
    const deleted = p('<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>silindi</w:delText></w:r></w:del>',
        numPr(3) + '<w:rPr><w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>');
    const result = await convertBody(item('bir', 1) + item('iki', 1) + deleted + item('üç', 1) + item('yeni', 3), {
        numbering: PROBE_NUMBERING
    });
    assert.ok(!result.content.includes('silindi'));
    // The restart applies at list 3's first converted paragraph
    assert.deepEqual(listIds(result, ['bir', 'iki', 'üç', 'yeni']), { bir: '1', iki: '1', üç: '1', yeni: '3' });
});

test('a list paragraph written without its marker doesn\'t restart or start a group', async () => {
    // The first paragraph of restarting list 3 in a vertical merge's continuation cell, written empty
    const cell = (content, merge = '') => `<w:tc><w:tcPr>${merge}</w:tcPr>${content}</w:tc>`;
    const merged = '<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>' +
        `<w:tr>${cell(plain('üst'), '<w:vMerge w:val="restart"/>')}</w:tr>` +
        `<w:tr>${cell(item('gizli', 3), '<w:vMerge/>')}</w:tr></w:tbl>`;
    const inCell = await convertBody(item('önce', 1) + merged + item('sonra', 1) + item('yeni', 3), { numbering: PROBE_NUMBERING });
    assert.deepEqual(listIds(inCell, ['önce', 'sonra', 'yeni']), { 'önce': '1', sonra: '1', yeni: '3' });

    // A list paragraph holding only a page break is written as the break alone
    const pageBreak = p('<w:r><w:br w:type="page"/></w:r>', numPr(3));
    const broken = await convertBody(item('önce', 1) + pageBreak + item('sonra', 1) + item('yeni', 3), { numbering: PROBE_NUMBERING });
    assert.deepEqual(listIds(broken, ['önce', 'sonra', 'yeni']), { 'önce': '1', sonra: '1', yeni: '3' });
});

test('a marker that isn\'t written counts nothing: a level without a number, a paragraph joined by a hidden mark', async () => {
    // List 2 replaces level 0 with a level without a number (numFmt none)
    const none = `<w:lvlOverride w:ilvl="0">${lvl(0, 'none', '')}</w:lvlOverride>`;
    const unnumbered = await convertBody(item('bir', 1) + item('numarasız', 2) + item('iki', 1), {
        numbering: abstract(10) + num(1, 10) + num(2, 10, none)
    });
    assert.deepEqual(listIds(unnumbered, ['bir', 'iki']), { bir: '1', iki: '1' });
    assert.equal(paragraphOf(unnumbered.doc, unnumbered.content, 'bir').nextElementSibling.getAttribute('ListId'), null);

    // A hidden paragraph mark joins the first item of restarting list 3 to list 1's item, which keeps
    // list 1's marker: list 3 restarts at its first written item
    const hiddenMark = p(r('önce'), numPr(1) + '<w:rPr><w:vanish/></w:rPr>');
    const joined = await convertBody(hiddenMark + item('katılan', 3) + item('sonra', 1) + item('yeni', 3), {
        numbering: PROBE_NUMBERING
    });
    assert.ok(joined.content.includes('öncekatılan'));
    const ids = listIds(joined, ['sonra', 'yeni']);
    assert.equal(ids.sonra, '1');
    assert.notEqual(ids.yeni, '1');
});

test('a deeper restart to a bullet the UDF keeps gives no note', async () => {
    const bullet = `<w:lvlOverride w:ilvl="1">${lvl(1, 'bullet', '•')}</w:lvlOverride>`;
    const result = await convertBody(item('A1', 1) + item('a-sub', 1, 1) + item('nokta', 2, 1), {
        numbering: abstract(10) + num(1, 10) + num(2, 10, bullet)
    });
    assert.equal(paragraphOf(result.doc, result.content, 'nokta').getAttribute('BulletType'), 'BULLET_TYPE_ELLIPSE');
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a numId too long for a safe integer doesn\'t hold up new ListIds', async () => {
    // The header takes ids 1 and 5, so the body's groups need new ones
    const big = '99999999999999999999';
    const numbering = abstract(1) + abstract(2) + abstract(3) + num(1, 1) + num(5, 2) + num(big, 3);
    const result = await convertBody(item('Gövde-bir', 1) + item('Gövde-beş', 5) + item('Gövde-büyük', big), {
        numbering,
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: item('Üst-bir', 1) + item('Üst-beş', 5) }]
    });
    const ids = Object.values(listIds(result, ['Üst-bir', 'Üst-beş', 'Gövde-bir', 'Gövde-beş', 'Gövde-büyük']));
    assert.equal(new Set(ids).size, ids.length, ids.join());
});

test('a level its list doesn\'t define counts on its own, apart from the abstract numbering\'s count', async () => {
    // Abstract 10 defines only level 0; list 3's level-1 paragraph is written by the numId guess
    const result = await convertBody(item('bir', 1) + item('iki', 3) + item('tahmin', 3, 1) + item('üç', 1), {
        numbering: abstract(10, lvl(0)) + num(1, 10) + num(3, 10)
    });
    const ids = listIds(result, ['bir', 'iki', 'tahmin', 'üç']);
    assert.equal(ids.bir, '1');
    assert.equal(ids.iki, '1');
    assert.equal(ids['üç'], '1');
    assert.notEqual(ids.tahmin, '1');
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'listMarkers', count: 1, examples: ['tahmin'] }]);
});

test('a malformed numId that names an object property converts like any list missing from numbering.xml', async () => {
    const result = await convertBody(item('bir', 'constructor') + item('iki', 1), { numbering: PROBE_NUMBERING });
    assert.ok(result.content.includes('bir'));
    assert.equal(paragraphOf(result.doc, result.content, 'iki').getAttribute('ListId'), '1');
});

test('a level override that replaces level 0 restarts like a start override', async () => {
    const replace = `<w:lvlOverride w:ilvl="0">${lvl(0)}</w:lvlOverride>`;
    const result = await convertBody(item('bir', 1) + item('yeni', 2) + item('devam', 1), {
        numbering: abstract(10) + num(1, 10) + num(2, 10, replace)
    });
    assert.deepEqual(listIds(result, ['bir', 'yeni', 'devam']), { bir: '1', yeni: '2', devam: '2' });
});

test('a restart only at a deeper level keeps the group and reports the restarted paragraphs', async () => {
    // LibreOffice: 1. a. b. / a. 2. / 3. — list 2's level 1 restarts while level 0 continues
    const numbering = abstract(10) + num(1, 10) + num(2, 10, startOverride(1));
    const result = await convertBody(item('A1', 1) + item('a-sub', 1, 1) + item('a-sub2', 1, 1) + plain('x') +
        item('B-sub', 2, 1) + item('B2', 2) + plain('x') + item('A3', 1), { numbering });
    assert.deepEqual(listIds(result, ['A1', 'a-sub', 'B-sub', 'B2', 'A3']), { A1: '1', 'a-sub': '1', 'B-sub': '1', B2: '1', A3: '1' });
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'listMarkers', count: 1, examples: ['B-sub'] }]);

    // List 1 reaches b. at level 1, list 2 restarts that level at a., and list 1 goes on at level 1:
    // LibreOffice shows b. there, the UDF group's count d., until a level-0 item restarts level 1 in both
    const continued = await convertBody(item('A1', 1) + item('a-sub', 1, 1) + item('b-sub', 1, 1) +
        item('B-sub', 2, 1) + item('c-sub', 1, 1) + item('A2', 1) + item('a-again', 1, 1), { numbering });
    assert.deepEqual(findingSummaries(continued.parsed.findings), [{ code: 'listMarkers', count: 2, examples: ['B-sub', 'c-sub'] }]);

    // Right after a level-0 item, level 1 starts at a. anyway, so the restart changes nothing
    const afterItem = await convertBody(item('A1', 1) + item('a-sub', 1, 1) + item('B1', 2) + item('B-sub', 2, 1), { numbering });
    assert.deepEqual(findingSummaries(afterItem.parsed.findings), []);

    // Used on its own, the restart changes no number, so nothing is reported
    const alone = await convertBody(item('B1', 2) + item('B-sub', 2, 1), { numbering });
    assert.deepEqual(listIds(alone, ['B1', 'B-sub']), { B1: '2', 'B-sub': '2' });
    assert.deepEqual(findingSummaries(alone.parsed.findings), []);
});

test('separate abstract numberings never share a ListId, whatever their numIds', async () => {
    // Abstract 5's lists 7 and 8 (8 restarts), abstract 6's lists 1, 2 and 3 (3 restarts)
    const numbering = abstract(5) + abstract(6) + num(7, 5) + num(8, 5, startOverride(0)) +
        num(1, 6) + num(2, 6) + num(3, 6, startOverride(0));
    const result = await convertBody(item('x7', 7) + item('y1', 1) + item('x8', 8) + item('y2', 2) +
        item('x7b', 7) + item('y3', 3) + item('y1b', 1), { numbering });
    const ids = listIds(result, ['x7', 'x8', 'x7b', 'y1', 'y2', 'y3', 'y1b']);
    assert.deepEqual(ids, { x7: '7', x8: '8', x7b: '8', y1: '1', y2: '1', y3: '3', y1b: '3' });
    const groupsOf = texts => new Set(texts.map(text => ids[text]));
    for (const id of groupsOf(['x7', 'x8', 'x7b'])) assert.ok(!groupsOf(['y1', 'y2', 'y3', 'y1b']).has(id), id);
});

test('lists that take their levels from one list style continue one count', async () => {
    // Abstract 0 holds list style LS's levels and list 1 is LS's own list; abstracts 1 and 2 link
    // to LS. LibreOffice numbers S-one to V-four 1. to 5.
    const numbering =
        `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:styleLink w:val="LS"/>${DECIMAL_LETTER}</w:abstractNum>` +
        '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="LS"/></w:abstractNum>' +
        '<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="multilevel"/><w:numStyleLink w:val="LS"/></w:abstractNum>' +
        num(1, 0) + num(5, 1) + num(6, 2) + num(7, 1);
    const styles = '<w:style w:type="numbering" w:customStyle="1" w:styleId="LS"><w:name w:val="LS"/>' +
        '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>';
    const result = await convertBody(item('S-one', 5) + item('S-two', 5) + plain('x') + item('T-three', 6) + plain('x') +
        item('U-own', 1) + plain('x') + item('V-four', 7), { numbering, styles });
    assert.deepEqual(listIds(result, ['S-one', 'S-two', 'T-three', 'U-own', 'V-four']),
        { 'S-one': '5', 'S-two': '5', 'T-three': '5', 'U-own': '5', 'V-four': '5' });
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('bullet lists group the same way', async () => {
    const bullets = lvl(0, 'bullet', '•');
    const result = await convertBody(item('nokta', 3) + plain('x') + item('nokta2', 4), {
        numbering: abstract(1, bullets) + num(3, 1) + num(4, 1)
    });
    assert.deepEqual(listIds(result, ['nokta', 'nokta2']), { nokta: '3', nokta2: '3' });
    assert.equal(paragraphOf(result.doc, result.content, 'nokta2').getAttribute('Bulleted'), 'true');
});

test('lists in table cells continue the body\'s count in document order', async () => {
    const result = await convertBody(item('gövde', 1) + tbl(item('hücre', 2) + item('hücre-yeni', 3)) + item('sonra', 1), {
        numbering: PROBE_NUMBERING
    });
    assert.deepEqual(listIds(result, ['gövde', 'hücre', 'hücre-yeni', 'sonra']),
        { 'gövde': '1', 'hücre': '1', 'hücre-yeni': '3', 'sonra': '3' });
});

test('a header\'s lists count on their own, by the same rule', async () => {
    // LibreOffice numbers the header 1. 2. and the body 1. 2.: the header's count doesn't carry into the body
    const result = await convertBody(item('Gövde-bir', 2) + item('Gövde-iki', 1), {
        numbering: PROBE_NUMBERING,
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: item('Üst-bir', 1) + item('Üst-iki', 2) }]
    });
    assert.deepEqual(listIds(result, ['Üst-bir', 'Üst-iki', 'Gövde-bir', 'Gövde-iki']),
        { 'Üst-bir': '1', 'Üst-iki': '1', 'Gövde-bir': '2', 'Gövde-iki': '2' });

    // The body's group starting at the numId the header's took gets a new id: no two groups share one
    const same = await convertBody(item('Gövde-bir', 1) + item('Gövde-iki', 2), {
        numbering: PROBE_NUMBERING,
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: item('Üst-bir', 1) }]
    });
    const ids = listIds(same, ['Üst-bir', 'Gövde-bir', 'Gövde-iki']);
    assert.equal(ids['Üst-bir'], '1');
    assert.equal(ids['Gövde-bir'], ids['Gövde-iki']);
    assert.notEqual(ids['Gövde-bir'], '1');
    assert.ok(!['2', '3', '4'].includes(ids['Gövde-bir']), 'not a numId another list may take');
});

test('lists not continued keep their behavior: numId 0, a numId naming no list, and an unreadable numbering part', async () => {
    const result = await convertBody(item('kapalı', 0) + item('yok', 9) + item('var', 1), { numbering: PROBE_NUMBERING });
    assert.equal(paragraphOf(result.doc, result.content, 'kapalı').getAttribute('ListId'), null);
    assert.equal(paragraphOf(result.doc, result.content, 'yok').getAttribute('ListId'), null);
    assert.equal(paragraphOf(result.doc, result.content, 'var').getAttribute('ListId'), '1');

    // The numId guess: each list is its own group, with its numId, and is reported as before
    const unreadable = await convertBody(item('bir', 1) + item('iki', 2), { numbering: '<w:abstractNum' });
    assert.deepEqual(listIds(unreadable, ['bir', 'iki']), { bir: '1', iki: '2' });
    assert.deepEqual(findingSummaries(unreadable.parsed.findings), [{ code: 'damagedParts', count: 1, examples: ['numbering.xml'] }, { code: 'listMarkers', count: 2, examples: ['bir', 'iki'] }]);
});
