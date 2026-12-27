const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const W16SE = 'xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex"';
const p = runs => `<w:p>${runs}</w:p>`;
const r = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const t = text => `<w:t xml:space="preserve">${text}</w:t>`;
/** Content Word wraps for its newer versions: a Choice this converter doesn't read, and the Fallback it does */
const alternate = (fallback, choice = '', requires = 'w16se') => `<mc:AlternateContent ${W16SE}><mc:Choice Requires="${requires}">${choice}</mc:Choice>` +
    `<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
/** An emoji as Word writes it: its font and the character both in mc:AlternateContent */
const emoji = (character, code) => r(alternate(t(character), `<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="${code}"/>`),
    alternate('<w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>', '<w:rFonts w:hint="default"/>'));

const paragraphs = ({ doc, content }) => [...doc.querySelectorAll('elements paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
const codes = parsed => findingSummaries(parsed.findings).map(finding => finding.code);

test('an emoji Word wraps in mc:AlternateContent is written once, in its font, in the body, a cell, the header and a note', async () => {
    const line = p(r(t('Onaylandı ')) + emoji('😊', '1F60A') + r(t(' sonra')));
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(emoji('✔', '2714'))}</w:tc></w:tr></w:tbl>`;
    const result = await convertBody(line + cell + p(r(t('Not')) + r('<w:footnoteReference w:id="1"/>')), {
        footnotes: { 1: line },
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: line }]
    });
    const texts = paragraphs(result);
    assert.equal(texts[0], 'Onaylandı 😊 sonra');
    assert.ok(texts.includes('✔'), 'the cell');
    assert.equal(texts.filter(text => text.includes('Onaylandı 😊 sonra')).length, 3, 'the header, the body and the note');
    assert.match([...result.doc.querySelectorAll('header [startOffset]')].map(el => textOf(el, result.content)).join(''), /Onaylandı 😊 sonra/);
    const written = [...result.doc.querySelectorAll('elements content')].find(el => textOf(el, result.content) === '😊');
    assert.equal(written.getAttribute('family'), 'Segoe UI Emoji');
    assert.deepEqual(codes(result.parsed), ['notesMoved']);
});

test('every kind of run content in the read branch is written in its place, and nothing of the other branch', async () => {
    const inner = `${t('Ek ')}<w:tab/>${t('1')}<w:br/><w:sym w:font="Wingdings" w:char="F0FE"/><w:noBreakHyphen/>`;
    const result = await convertBody(p(r(t('[') + alternate(inner, t('okunmaz')) + t(']'))));
    assert.deepEqual(paragraphs(result), ['[Ek \t1\n☑-]']);
    // A Choice whose namespace is read wins, and the Fallback stays unread
    const chosen = await convertBody(p(r(t('X') + alternate(t('okunmaz'), `${t('A')}<w:tab/>${t('B')}`, 'wps') + t('Y'))));
    assert.deepEqual(paragraphs(chosen), ['XA\tBY']);
});

test('a hidden run, a field instruction and a hidden emoji are read through mc:AlternateContent too', async () => {
    const hidden = await convertBody(p(r(t('Açık')) + r(alternate(t('gizli 📞')), '<w:vanish/>')));
    assert.deepEqual(paragraphs(hidden), ['Açık']);
    assert.deepEqual(findingSummaries(hidden.parsed.findings), [{ code: 'hiddenText', count: 1, examples: ['gizli 📞'] }]);

    const field = await convertBody(p(r(t('Bkz. ')) + r(alternate('<w:fldChar w:fldCharType="begin"/>')) +
        r(alternate('<w:instrText> REF ek </w:instrText>')) + r(alternate('<w:fldChar w:fldCharType="separate"/>')) +
        r(alternate(t('Ek 📎'))) + r(alternate('<w:fldChar w:fldCharType="end"/>'))));
    assert.deepEqual(paragraphs(field), ['Bkz. Ek 📎']);
});
