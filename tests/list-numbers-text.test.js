const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// The numbers and bullets a list shows. Each paragraph's marker is worked out as Word shows it
// (MS-DOC 2.4.6.4; MS-OI29500, 17.9): a list whose markers the UDF's own count draws exactly keeps
// its list attributes, any other has its markers written as text, with a tab and a hanging indent.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const numPr = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (text, ilvl = 0, numId = 1, pPr = '') => p(r(text), numPr(numId, ilvl) + pPr);
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';

/** A w:lvl; numFmt may be the whole element. before goes in after w:numFmt, after at its end */
const lvl = (ilvl, numFmt, lvlText, { start = 1, before = '', after = '' } = {}) =>
    `<w:lvl w:ilvl="${ilvl}">${start === null ? '' : `<w:start w:val="${start}"/>`}` +
    (numFmt.startsWith('<') ? numFmt : `<w:numFmt w:val="${numFmt}"/>`) + before +
    `<w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/>${after}</w:lvl>`;
const hanging = (left, by = 360) => `<w:pPr><w:ind w:left="${left}" w:hanging="${by}"/></w:pPr>`;
const abstract = (id, levels) => `<w:abstractNum w:abstractNumId="${id}">${levels}</w:abstractNum>`;
const num = (numId, abstractNumId, overrides = '') =>
    `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/>${overrides}</w:num>`;
const override = (ilvl, inner) => `<w:lvlOverride w:ilvl="${ilvl}">${inner}</w:lvlOverride>`;
const list = levels => ({ numbering: abstract(0, levels) + num(1, 0) });

const FORMS = {
    DOT: n => `${n}.`, PARENTHESIS: n => `${n})`, TRE: n => `${n}-`
};
const FAMILIES = {
    NUMBER: String, CHAR_SMALL: n => String.fromCharCode(96 + n), CHAR_BIG: n => String.fromCharCode(64 + n),
    ROMAN_SMALL: n => ['', 'i', 'ii', 'iii', 'iv', 'v'][n], ROMAN_BIG: n => ['', 'I', 'II', 'III', 'IV', 'V'][n]
};

/**
 * Each body paragraph as a reader sees it: an automatic item's marker, counted by ListId and
 * ListLevel, in square brackets, then the text; '---' for a page break
 */
function shown({ doc, content }) {
    const counts = {};
    return [...doc.querySelectorAll('elements > paragraph, elements > page-break')].map(el => {
        if (el.localName === 'page-break') return '---';
        const text = [...el.children].map(child => textOf(child, content)).join('').replace(/[\u200b\n]/g, '');
        if (el.getAttribute('Bulleted') === 'true') return `[${el.getAttribute('BulletType').replace('BULLET_TYPE_', '')}] ${text}`;
        if (el.getAttribute('Numbered') !== 'true') return text;
        const levels = counts[el.getAttribute('ListId')] ||= [];
        const level = Number(el.getAttribute('ListLevel'));
        levels.length = level + 1;
        levels[level] = (levels[level] || 0) + 1;
        const [, family, form] = /^NUMBER_TYPE_(\w+)_(DOT|PARENTHESIS|TRE)$/.exec(el.getAttribute('NumberType'));
        return `[${FORMS[form](FAMILIES[family](levels[level]))}] ${text}`;
    });
}
const codes = ({ parsed }) => Object.fromEntries([...parsed.findings].map(f => [f.code, f.count]));
const paragraphOf = ({ doc, content }, text) =>
    [...doc.querySelectorAll('content')].find(c => textOf(c, content) === text).closest('paragraph');
const layoutOf = (result, text) => ['LeftIndent', 'FirstLineIndent', 'TabSet'].map(name => paragraphOf(result, text).getAttribute(name));

test('multi-level numbers are written as text, with a tab to a hanging indent', async () => {
    const result = await convertBody(item('GENEL') + item('Taraflar', 1) + item('Konu', 1) + item('Alt', 2) + item('SÜRE') + item('Başlangıç', 1),
        list(lvl(0, 'decimal', '%1.', { after: hanging(720) }) + lvl(1, 'decimal', '%1.%2.', { after: hanging(1440) }) +
            lvl(2, 'lowerLetter', '%1.%2.%3)')));
    assert.deepEqual(shown(result), ['1.\tGENEL', '1.1.\tTaraflar', '1.2.\tKonu', '1.2.a)\tAlt', '2.\tSÜRE', '2.1.\tBaşlangıç']);
    assert.equal(result.doc.querySelector('paragraph[ListId]'), null);
    const [left, firstLine, tabSet] = layoutOf(result, 'Taraflar');
    assert.deepEqual([left, firstLine, tabSet.split(',')[0]], ['72.0', '-18.0', '72.0:0:0']);
    assert.deepEqual(codes(result), { listNumbersAsText: 6 });
    assert.equal(result.parsed.findings[0].examples[1], '1.1. Taraflar');
});

test('number text, other starts and other formats are written as Word shows them', async () => {
    const custom = format => `<w:numFmt w:val="custom" w:format="${format}"/>`;
    const cases = [
        [lvl(0, 'decimal', 'MADDE %1 -'), 'MADDE 1 -', 'MADDE 2 -'],
        [lvl(0, 'lowerLetter', '(%1)'), '(a)', '(b)'],
        [lvl(0, 'decimal', 'EK-%1:'), 'EK-1:', 'EK-2:'],
        [lvl(0, 'decimal', '%1.', { start: 5 }), '5.', '6.'],
        [lvl(0, 'lowerLetter', '%1)', { start: 26 }), 'z)', 'aa)'],
        [lvl(0, 'decimalZero', '%1.'), '01.', '02.'],
        [lvl(0, 'ordinalText', '%1'), 'Birinci', 'İkinci'],
        [lvl(0, 'ordinalText', '%1', { start: 20 }), 'Yirminci', 'Yirmi birinci'],
        [lvl(0, 'cardinalText', '%1', { start: 101 }), 'Yüz bir', 'Yüz iki'],
        [lvl(0, 'ordinalText', '%1', { start: 20, after: '<w:rPr><w:lang w:val="en-US"/></w:rPr>' }), 'Twentieth', 'Twenty-first'],
        [lvl(0, 'ordinal', '%1', { after: '<w:rPr><w:lang w:val="en-US"/></w:rPr>' }), '1st', '2nd'],
        [lvl(0, 'numberInDash', '%1'), '- 1 -', '- 2 -'],
        [lvl(0, custom('001, 002, 003, ...'), '%1.', { start: 9 }), '009.', '010.'],
        [lvl(0, custom('a, ç, ĝ, ...'), '%1)', { start: 4 }), 'ç)', 'd)'],
        [lvl(0, custom('A, Ç, Ĝ, ...'), '%1)', { start: 11 }), 'I)', 'İ)']
    ];
    for (const [level, first, second] of cases) {
        const result = await convertBody(item('bir') + item('iki'), list(level));
        assert.deepEqual(shown(result), [`${first}\tbir`, `${second}\tiki`]);
        assert.deepEqual(codes(result), { listNumbersAsText: 2 }, first);
    }
});

test('letters past z are doubled as in Word, so the whole list is written as text', async () => {
    const result = await convertBody(Array.from({ length: 27 }, (_, i) => item(`k${i}`)).join(''), list(lvl(0, 'lowerLetter', '%1)')));
    assert.equal(shown(result)[0], 'a)\tk0');
    assert.equal(shown(result)[26], 'aa)\tk26');
});

test('a custom format inside mc:AlternateContent is read, and one that isn\'t known is reported', async () => {
    const wrapped = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<mc:Choice xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" Requires="w14">' +
        '<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/></mc:Choice>' +
        '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>';
    const padded = await convertBody(item('bir') + item('iki'), list(lvl(0, wrapped, '%1.')));
    assert.deepEqual(shown(padded), ['001.\tbir', '002.\tiki']);

    // The number text around an unknown format's number is kept
    const unknown = await convertBody(item('bir'), list(lvl(0, 'hebrew1', 'Bölüm %1')));
    assert.deepEqual(shown(unknown), ['Bölüm 1\tbir']);
    assert.deepEqual(codes(unknown), { listMarkers: 1 });
});

test('a level text that is empty, or names a deeper level, shows no number; one with spaces around the number is automatic', async () => {
    for (const text of ['', ' ', '%2.']) {
        const result = await convertBody(item('bir') + item('iki'), list(lvl(0, 'decimal', text)));
        assert.deepEqual(shown(result), ['bir', 'iki'], `"${text}"`);
        assert.deepEqual(codes(result), {});
    }
    const spaced = await convertBody(item('bir') + item('iki'), list(lvl(0, 'decimal', ' %1.\u00a0')));
    assert.deepEqual(shown(spaced), ['[1.] bir', '[2.] iki']);
    assert.deepEqual(codes(spaced), {});
});

test('the text of a level without a number is written', async () => {
    const result = await convertBody(item('Süre kesindir.') + item('Tanık', 1), list(
        lvl(0, 'none', 'DİKKAT:', { before: '<w:suff w:val="space"/>' }) + lvl(1, 'none', '', { before: '<w:suff w:val="nothing"/>' })));
    assert.deepEqual(shown(result), ['DİKKAT: Süre kesindir.', 'Tanık']);
    assert.deepEqual(codes(result), { listNumbersAsText: 1 });
});

test('an unnumbered heading level restarts the level below it', async () => {
    const result = await convertBody(item('AÇIKLAMALAR') + item('a', 1) + item('b', 1) + item('NEDENLER') + item('c', 1) + item('d', 1),
        list(lvl(0, 'none', '') + lvl(1, 'decimal', '%2.')));
    assert.deepEqual(shown(result), ['AÇIKLAMALAR', '[1.] a', '[2.] b', 'NEDENLER', '[1.] c', '[2.] d']);
    assert.deepEqual(codes(result), {});
});

test('w:lvlRestart: 0 never restarts, and N only after a level above N', async () => {
    const levels = restart => lvl(0, 'upperRoman', '%1.') + lvl(1, 'upperLetter', '%2.') +
        lvl(2, 'decimal', '%3.', { before: `<w:lvlRestart w:val="${restart}"/>` });
    const body = item('I') + item('A', 1) + item('x', 2) + item('B', 1) + item('y', 2) + item('II') + item('C', 1) + item('z', 2);
    const numbers = async restart => shown(await convertBody(body, list(levels(restart)))).filter(line => /[xyz]$/.test(line));
    assert.deepEqual(await numbers(0), ['1.\tx', '2.\ty', '3.\tz']);
    assert.deepEqual(await numbers(1), ['1.\tx', '2.\ty', '1.\tz']);
    assert.deepEqual(await numbers(2), ['[1.] x', '[1.] y', '[1.] z']);
});

test('only w:startOverride restarts a list; a level override changes the level\'s look', async () => {
    const levels = lvl(0, 'decimal', '%1.') + lvl(1, 'lowerLetter', '%2)');
    const body = item('a') + item('b') + item('c', 0, 2) + item('d', 0, 2) + item('e');
    const look = await convertBody(body, {
        numbering: abstract(0, levels) + num(1, 0) + num(2, 0, override(0, lvl(0, 'decimal', '%1)', { start: 9 })))
    });
    assert.deepEqual(shown(look), ['[1.] a', '[2.] b', '[3)] c', '[4)] d', '[5.] e']);
    const restart = await convertBody(body, {
        numbering: abstract(0, levels) + num(1, 0) + num(2, 0, override(0, '<w:startOverride w:val="1"/>'))
    });
    assert.deepEqual(shown(restart), ['[1.] a', '[2.] b', '[1.] c', '[2.] d', '[3.] e']);
});

test('a numbered paragraph holding only a page break is counted and written before the break', async () => {
    const result = await convertBody(item('a') + p(PAGE_BREAK, numPr(1)) + item('b'), list(lvl(0, 'decimal', '%1.')));
    assert.deepEqual(shown(result), ['[1.] a', '[2.] ', '---', '[3.] b']);

    const text = await convertBody(item('a') + p(PAGE_BREAK, numPr(1)) + p(PAGE_BREAK + r('b'), numPr(1)), list(lvl(0, 'decimal', '(%1)')));
    assert.deepEqual(shown(text), ['(1)\ta', '(2)\t', '---', '---', '(3)\tb']);

    // In a cell the break is a line break inside the item, after its number
    const cell = await convertBody('<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
        `${p(PAGE_BREAK + r('b'), numPr(1))}</w:tc></w:tr></w:tbl>`, list(lvl(0, 'decimal', '(%1)')));
    assert.ok(cell.content.startsWith('(1)\t\n'), JSON.stringify(cell.content));

    // Without a marker only the break is written
    const none = await convertBody(item('a') + p(PAGE_BREAK, numPr(1)) + item('b'), list(lvl(0, 'none', '')));
    assert.deepEqual(shown(none), ['a', '---', 'b']);
});

test('an empty paragraph that only ends a section isn\'t counted', async () => {
    const result = await convertBody(item('a') + p('', numPr(1) + '<w:sectPr/>') + item('b'), list(lvl(0, 'decimal', '%1.')));
    assert.deepEqual(shown(result).filter(line => /[ab]$/.test(line)), ['[1.] a', '[2.] b']);
});

test('a level without w:start starts at 0, which has no letter', async () => {
    const decimal = await convertBody(item('a') + item('b'), list(lvl(0, 'decimal', '%1.', { start: null })));
    assert.deepEqual(shown(decimal), ['0.\ta', '1.\tb']);
    const letter = await convertBody(item('a') + item('b'), list(lvl(0, 'lowerLetter', '%1)', { start: null })));
    assert.deepEqual(shown(letter), [')\ta', 'a)\tb']);
});

test('w:isLgl shows every number of the level in decimal, unless it is off', async () => {
    const legal = value => lvl(1, 'lowerLetter', '%1.%2', { before: `<w:isLgl${value}/>` });
    const body = item('a') + item('b', 1);
    assert.deepEqual(shown(await convertBody(body, list(lvl(0, 'upperRoman', 'MADDE %1') + legal('')))), ['MADDE I\ta', '1.1\tb']);
    assert.deepEqual(shown(await convertBody(body, list(lvl(0, 'upperRoman', 'MADDE %1') + legal(' w:val="0"')))), ['MADDE I\ta', 'I.a\tb']);

    const own = await convertBody(item('a') + item('b'), list(lvl(0, 'upperRoman', '%1.', { before: '<w:isLgl/>' })));
    assert.deepEqual(shown(own), ['[1.] a', '[2.] b']);
    assert.deepEqual(codes(own), {});
});

test('bullets with no BulletType keep their character as text', async () => {
    const font = name => ({ after: `<w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/></w:rPr>` });
    const cases = [['-', {}, '-'], ['–', {}, '–'], ['o', font('Courier New'), 'o'], ['\uf0fc', font('Wingdings'), '✓']];
    for (const [text, options, expected] of cases) {
        const result = await convertBody(item('a') + item('b'), list(lvl(0, 'bullet', text, options)));
        assert.deepEqual(shown(result), [`${expected}\ta`, `${expected}\tb`]);
        assert.deepEqual(codes(result), { listNumbersAsText: 2 });
    }
    // The symbol font itself isn't written with the character it stands for
    const check = await convertBody(item('a'), list(lvl(0, 'bullet', '\uf0fc', font('Wingdings'))));
    assert.equal(check.doc.querySelector('content[family="Wingdings"]'), null);

    for (const [text, type] of [['▶', 'ARROW'], ['◼', 'RECTANGLE'], ['❏', 'RECTANGLE_D']]) {
        assert.deepEqual(shown(await convertBody(item('a'), list(lvl(0, 'bullet', text)))), [`[${type}] a`]);
    }
});

test('numbers under a bullet start again at 1 whether or not the editor counts the bullet', async () => {
    const result = await convertBody(item('x') + item('a', 1) + item('b', 1) + item('y') + item('c', 1),
        list(lvl(0, 'bullet', '•') + lvl(1, 'decimal', '%2.')));
    assert.deepEqual(shown(result), ['[ELLIPSE] x', '[1.] a', '[2.] b', '[ELLIPSE] y', '[1.] c']);
    assert.notEqual(paragraphOf(result, 'c').getAttribute('ListId'), paragraphOf(result, 'b').getAttribute('ListId'));
});

test('a written marker has the paragraph mark\'s formatting with the level\'s over it, and w:suff after it', async () => {
    const mark = '<w:rPr><w:i/><w:sz w:val="28"/></w:rPr>';
    const level = suffix => list(lvl(0, 'decimal', 'Madde %1', {
        before: `<w:suff w:val="${suffix}"/>`, after: '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>'
    }));
    const result = await convertBody(item('metin', 0, 1, mark), level('space'));
    const [marker, text] = result.doc.querySelectorAll('elements content');
    assert.equal(textOf(marker, result.content), 'Madde 1 ');
    assert.deepEqual(['bold', 'italic', 'size'].map(name => marker.getAttribute(name)), ['true', 'true', '14']);
    assert.ok(marker.getAttribute('foreground'));
    assert.equal(textOf(text, result.content), 'metin');
    assert.notEqual(text.getAttribute('bold'), 'true');
    assert.deepEqual(shown(await convertBody(item('metin'), level('nothing'))), ['Madde 1metin']);
});

test('a level\'s indents apply over a paragraph style, under the paragraph\'s own, and under those of the style that names the list', async () => {
    const levels = lvl(0, 'decimal', '%1.', { after: hanging(1134) }) + lvl(1, 'lowerLetter', '%2)', { after: hanging(2268) });
    const style = (id, pPr) => `<w:style w:type="paragraph" w:styleId="${id}"><w:pPr>${pPr}</w:pPr></w:style>`;
    const styled = (id, text, pPr = '') => p(r(text), `<w:pStyle w:val="${id}"/>${pPr}`);
    const result = await convertBody(
        styled('ListParagraph', 'a', numPr(1)) + styled('ListParagraph', 'b', numPr(1, 1)) +
        styled('ListParagraph', 'c', numPr(1) + '<w:ind w:left="0" w:hanging="0"/>') + styled('Madde', 'd') + styled('Girintili', 'e'), {
            ...list(levels),
            styles: style('ListParagraph', '<w:ind w:left="720"/>') + style('Madde', numPr(1)) +
                style('Girintili', numPr(1) + '<w:ind w:left="1440"/>')
        });
    assert.deepEqual(['a', 'b', 'c', 'd', 'e'].map(text => layoutOf(result, text)[0]), ['56.7', '113.4', '0.0', '56.7', '72.0']);
});

test('lists in footnotes and endnotes are written with their markers, counted apart from the body', async () => {
    const reference = (type, id) => `<w:r><w:${type}Reference w:id="${id}"/></w:r>`;
    const result = await convertBody(
        item('gövde') + p(r('Metin') + reference('footnote', 2) + reference('footnote', 1) + reference('endnote', 1)), {
            ...list(lvl(0, 'decimal', '%1.')),
            footnotes: { 1: item('üç'), 2: p(r('Giriş')) + item('bir') + item('iki') },
            endnotes: { 1: p(r('Son')) + item('dört') }
        });
    const lines = shown(result);
    assert.equal(lines[0], '[1.] gövde');
    for (const line of ['1.\tbir', '2.\tiki', '1.\tdört']) assert.ok(lines.includes(line), `${line} in ${JSON.stringify(lines)}`);
    assert.ok(lines.some(line => line.endsWith('3.\tüç') && line !== '3.\tüç'), 'after the note\'s own number');
    assert.equal(codes(result).listNumbersAsText, 4);
});

test('a list whose level isn\'t defined is numbered 1., 2. whatever its numId', async () => {
    for (const numId of [2, 3]) {
        const result = await convertBody(item('a', 0, numId) + item('b', 0, numId), { numbering: num(numId, 9) });
        assert.deepEqual(shown(result), ['[1.] a', '[2.] b']);
        assert.deepEqual(codes(result), { listMarkers: 2 });
    }
});

test('formatting of an automatic list\'s number that its text doesn\'t have is reported', async () => {
    const level = (rPr, format = 'decimal', text = '%1.') => list(lvl(0, format, text, { after: `<w:rPr>${rPr}</w:rPr>` }));
    const run = (rPr, text) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const red = '<w:color w:val="FF0000"/>';
    for (const rPr of ['<w:b/>', '<w:i/>', '<w:u w:val="single"/>', '<w:strike/>', red, '<w:highlight w:val="yellow"/>', '<w:sz w:val="40"/>']) {
        const result = await convertBody(item('bir') + item('iki'), level(rPr));
        assert.deepEqual(shown(result), ['[1.] bir', '[2.] iki'], rPr);
        assert.deepEqual(codes(result), { listMarkerFormatting: 2 }, rPr);
        assert.equal(result.parsed.findings[0].examples[0], '1. bir');
    }
    // The number's formatting can come from the paragraph mark, and the level can turn off its text's
    assert.deepEqual(codes(await convertBody(item('bir', 0, 1, `<w:rPr>${red}</w:rPr>`), level(''))), { listMarkerFormatting: 1 });
    assert.deepEqual(codes(await convertBody(p(run('<w:b/>', 'bir'), numPr(1)), level('<w:b w:val="0"/>'))), { listMarkerFormatting: 1 });
    // Nothing to report: the text has the same, black is what auto draws, only the text is bold, half a point of size, or a bullet is bold
    for (const [body, options] of [
        [p(run('<w:b/>' + red, 'bir') + r(' iki'), numPr(1)), level('<w:b/>' + red)],
        [item('bir'), level('<w:color w:val="000000"/>')],
        [p(run('<w:sz w:val="23"/>', 'bir'), numPr(1)), level('<w:sz w:val="24"/>')],
        [p(run('<w:b/>', 'bir'), numPr(1)), level('')],
        [item('bir'), level('<w:b/><w:sz w:val="20"/>', 'bullet', '•')]
    ]) assert.deepEqual(codes(await convertBody(body, options)), {});
    // A colored bullet, and one written as text, which keeps its formatting
    assert.deepEqual(codes(await convertBody(item('bir'), level(red, 'bullet', '•'))), { listMarkerFormatting: 1 });
    assert.deepEqual(codes(await convertBody(item('bir'), level(red, 'decimal', '(%1)'))), { listNumbersAsText: 1 });
});

test('letters and Roman numerals an All Caps level or paragraph mark shows in capitals are written as text', async () => {
    const caps = '<w:rPr><w:caps/></w:rPr>';
    for (const [format, first] of [['lowerLetter', 'A)'], ['lowerRoman', 'İ)']]) {
        const levels = after => list(lvl(0, format, '%1)', { after }));
        assert.deepEqual(shown(await convertBody(item('x'), levels(caps))), [`${first}\tx`]);
        assert.deepEqual(shown(await convertBody(item('x', 0, 1, caps), levels(''))), [`${first}\tx`]);
    }
    assert.deepEqual(shown(await convertBody(item('x'), list(lvl(0, 'decimal', '%1)', { after: caps })))), ['[1)] x']);
});

test('lists in text boxes count apart from the body, which goes on after them', async () => {
    const box = inner => p('<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`);
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${item('hücre')}</w:tc></w:tr></w:tbl>`;
    const body = item('a') + box(item('kutu') + cell + p(r('son'))) + item('b');
    const written = async levels => shown(await convertBody(body, list(levels))).filter(line => /[ab]$|kutu/.test(line));
    assert.deepEqual(await written(lvl(0, 'decimal', '%1.')), ['[1.] a', '[1.] kutu', '[2.] b']);
    assert.deepEqual(await written(lvl(0, 'decimal', '(%1)')), ['(1)\ta', '(1)\tkutu', '(2)\tb']);
    const { doc } = await convertBody(body, list(lvl(0, 'decimal', '%1.')));
    assert.deepEqual([...doc.querySelectorAll('paragraph[ListId]')].map(el => el.getAttribute('ListId')), ['1', '2', '2', '1']);
});

test('a number format that is not known keeps the parenthesis after its number', async () => {
    const result = await convertBody(item('bir') + item('iki'), list(lvl(0, 'russianLower', '%1)')));
    assert.deepEqual(shown(result), ['[1)] bir', '[2)] iki']);
    assert.deepEqual(codes(result), { listMarkers: 2 });
});

test('a marker written as text counts as text of its row, and isn\'t lined up at a decimal stop', async () => {
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
        '<w:lvlText w:val="MADDE %1 -"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const row = (pPr, val) => '<w:tbl><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid>' +
        `<w:tr><w:trPr><w:trHeight w:val="${val}"/></w:trPr><w:tc><w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>Kira</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    const list = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

    // One line leaves space in a 1.6 cm row; the marker makes it more lines, which take some of it
    const spaceBelow = xml => Number((/ SpaceBelow="([\d.]+)"/.exec(xml) || [0, 0])[1]);
    const plainRow = await convertBody(row('', 900), { numbering });
    const listRow = await convertBody(row(list, 900), { numbering });
    assert.match(listRow.content, /^MADDE 1 -\tKira/);
    assert.ok(spaceBelow(plainRow.xml) > spaceBelow(listRow.xml), `${spaceBelow(plainRow.xml)} > ${spaceBelow(listRow.xml)}`);

    // A decimal stop lines up a cell's plain text, not a list item's
    const stop = '<w:tabs><w:tab w:val="decimal" w:pos="700"/></w:tabs>';
    assert.match((await convertBody(row(stop, 300), { numbering })).content, /^\tKira/);
    assert.match((await convertBody(row(list + stop, 300), { numbering })).content, /^MADDE 1 -\tKira/);
});

test('a list level is read with the measures, colors and on/off values other programs write', async () => {
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="3"/><w:isLgl w:val="False"/><w:numFmt w:val="upperRoman"/>' +
        '<w:lvlText w:val="(%1)"/><w:pPr><w:ind w:left="36pt" w:hanging="18pt"/></w:pPr><w:rPr><w:color w:val="#ff0000"/></w:rPr></w:lvl>' +
        '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const { doc, content } = await convertBody('<w:p><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Kalem</w:t></w:r></w:p>', { numbering });
    assert.match(content, /^\(III\)\tKalem/);
    const paragraph = doc.querySelector('paragraph');
    assert.equal(paragraph.getAttribute('LeftIndent'), '36.0');
    assert.equal(paragraph.getAttribute('FirstLineIndent'), '-18.0');
    assert.ok(paragraph.querySelector('content').hasAttribute('foreground'));
});

test('a list paragraph of a note whose marker shows nothing is written without one, and still counts', async () => {
    const definitions = {
        none: lvl(0, 'none', ''),
        'decimal without text': lvl(0, 'decimal', ''),
        'bullet without text': lvl(0, 'bullet', '')
    };
    const converted = async (footnote, options) => {
        const result = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), { ...options, footnotes: { 1: footnote } });
        return [shown(result).slice(-footnote.split('<w:p>').length + 1), codes(result)];
    };
    for (const [name, level] of Object.entries(definitions)) {
        assert.deepEqual(await converted(item('Örnek dipnot'), list(level)), [['1 Örnek dipnot'], { notesMoved: 1 }], name);
        assert.deepEqual(await converted(p(r('Örnek dipnot')) + item('devamı'), list(level)), [['1 Örnek dipnot', 'devamı'], { notesMoved: 1 }], name);
    }
    // The unnumbered item of level 0 starts the numbers of level 1
    const levels = list(lvl(0, 'decimal', '') + lvl(1, 'decimal', '%1.%2.'));
    assert.deepEqual(await converted(item('Giriş') + item('bir', 1) + item('Ara') + item('iki', 1), levels),
        [['1 Giriş', '1.1.\tbir', 'Ara', '2.1.\tiki'], { notesMoved: 1, listNumbersAsText: 2 }]);
});

test('a marker written as text whose hang is cut at the margin keeps its text beside it, before the paragraph\'s own stops', async () => {
    const TAB = '<w:r><w:tab/></w:r>';
    const RIGHT = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8505"/></w:tabs>';
    const stops = async (left, by, text = '%1-)', jc = 'left') => {
        const levels = lvl(0, 'decimal', text, { after: hanging(left, by) }).replace('<w:lvlJc w:val="left"/>', `<w:lvlJc w:val="${jc}"/>`);
        const result = await convertBody(p(r('Asıl alacak') + TAB + r('14.250,00 TL'), numPr(1) + RIGHT), list(levels));
        const [indent, first, tabSet] = layoutOf(result, 'Asıl alacak');
        return [indent, first, ...tabSet.split(',').filter(stop => parseFloat(stop) <= 425.3)];
    };
    assert.deepEqual(await stops(0, 426), ['0.0', null, '21.3:0:0', '425.3:2:1']);
    assert.deepEqual(await stops(-142, 426), ['0.0', null, '21.3:0:0', '425.3:2:1']);
    assert.deepEqual(await stops(142, 426), ['7.1', '-7.1', '7.1:0:0', '21.3:0:0', '425.3:2:1']);
    assert.deepEqual(await stops(426, 426), ['21.3', '-21.3', '21.3:0:0', '425.3:2:1']);
    // One aligned to end where the line starts stood wholly in the margin: the hang holds a short
    // one, a wider one needs its own room too
    assert.deepEqual(await stops(426, 426, '%1-)', 'right'), ['21.3', '-21.3', '21.3:0:0', '425.3:2:1']);
    assert.deepEqual(await stops(426, 426, 'Madde %1-)', 'right'), ['21.3', '-21.3', '21.3:0:0', '75.3:0:0', '425.3:2:1']);
});

test('a footnote\'s label keeps its text beside it too where the hang is cut', async () => {
    const TAB = '<w:r><w:tab/></w:r>';
    const note = p(r('(a)') + TAB + r('Asıl alacak') + TAB + r('14.250,00 TL'), '<w:tabs><w:tab w:val="right" w:pos="8505"/></w:tabs><w:ind w:left="0" w:hanging="426"/>');
    const result = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), { footnotes: { 1: note } });
    assert.match(layoutOf(result, 'Asıl alacak')[2], /^21\.3:0:0,425\.3:2:0/);
});
