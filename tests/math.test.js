const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// Word equations (Office Math, m:oMath): written as linear text and reported as equations

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="457200"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' ');

// Office Math building blocks, as Word writes them
const mr = text => `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>${text}</m:t></m:r>`;
const oMath = inner => `<m:oMath>${inner}</m:oMath>`;
const el = (name, inner) => `<m:${name}>${inner}</m:${name}>`;
const ctrlPr = '<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr>';
const frac = (num, den) => el('f', `<m:fPr>${ctrlPr}</m:fPr>` + el('num', num) + el('den', den));
const sup = (base, script) => el('sSup', `<m:sSupPr>${ctrlPr}</m:sSupPr>` + el('e', base) + el('sup', script));
const sub = (base, script) => el('sSub', el('e', base) + el('sub', script));
const subSup = (base, lower, upper) => el('sSubSup', el('e', base) + el('sub', lower) + el('sup', upper));
const rad = (degree, radicand) => el('rad', (degree === null ? '<m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>' : el('deg', degree)) +
    el('e', radicand));
const delim = (dPr, ...parts) => el('d', (dPr ? `<m:dPr>${dPr}</m:dPr>` : '') + parts.map(part => el('e', part)).join(''));
const chr = (name, value) => `<m:${name} m:val="${value}"/>`;
const nary = (naryPr, lower, upper, body) => el('nary', `<m:naryPr>${naryPr}${ctrlPr}</m:naryPr>` +
    el('sub', lower) + el('sup', upper) + el('e', body));
const func = (name, argument) => el('func', el('fName', name) + el('e', argument));

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);

test('an equation in a sentence is written as linear text where it stands, and reported with its place', async () => {
    const { content, parsed } = await convertBody(p(r('Faiz: ') + oMath(frac(mr('A'), mr('365'))) + r(' TL')));
    assert.equal(content, 'Faiz: A/365 TL');
    assert.deepEqual(finding(parsed, 'equations'), {
        code: 'equations', count: 1, examples: ['A/365'],
        occurrences: [{ example: 'A/365', location: { kind: 'paragraph', paragraph: 1 } }]
    });
});

const LINEAR_FORMS = [
    ['a fraction with a compound numerator', frac(mr('a+b'), mr('2')), '(a+b)/2'],
    ['a fraction whose numerator is already bracketed', frac(delim('', mr('a+b')), mr('2')), '(a+b)/2'],
    ['a fraction whose numerator is a delimiter without brackets',
        frac(delim(chr('begChr', '') + chr('endChr', ''), mr('a+b')), mr('2')), '(a+b)/2'],
    ['a fraction whose numerator is a delimiter with only a begin bracket',
        frac(delim(chr('begChr', '{') + chr('endChr', ''), mr('a+b')), mr('2')), '({a+b)/2'],
    ['a fraction of decimal numbers', frac(mr('1.5'), mr('365')), '1.5/365'],
    ['a superscript', sup(mr('x'), mr('2')), 'x^2'],
    ['a compound superscript', sup(mr('x'), mr('n+1')), 'x^(n+1)'],
    ['a subscript', sub(mr('x'), mr('i')), 'x_i'],
    ['a subscript and superscript', subSup(mr('x'), mr('i'), mr('2')), 'x_i^2'],
    ['a square root with its degree hidden', rad(null, mr('x')), '√(x)'],
    ['a square root with no degree element', el('rad', el('e', mr('x'))), '√(x)'],
    ['a cube root', rad(mr('3'), mr('x')), '3√(x)'],
    ['a delimiter with its own brackets and two parts', delim(chr('begChr', '[') + chr('endChr', ']'), mr('a'), mr('b')), '[a|b]'],
    ['a delimiter with the default brackets and a separator', delim(chr('sepChr', ';'), mr('a'), mr('b')), '(a;b)'],
    ['a delimiter with no end bracket', delim(chr('begChr', '{') + chr('endChr', ''), mr('x')), '{x'],
    ['a summation with both limits', nary(chr('chr', '∑'), mr('i=1'), mr('n'), mr('i')), '∑_(i=1)^n i'],
    ['an integral, the default operator, with its limits hidden',
        nary('<m:subHide m:val="on"/><m:supHide/>', '', '', mr('f(x)dx')), '∫ f(x)dx'],
    ['a function', func(mr('sin'), mr('x')), 'sin x'],
    ['an accent', el('acc', `<m:accPr>${chr('chr', '\u0303')}${ctrlPr}</m:accPr>` + el('e', mr('x'))), 'x\u0303'],
    ['an accent with no character of its own, a hat', el('acc', el('e', mr('x'))), 'x\u0302'],
    ['a bar over a compound', el('bar', `<m:barPr><m:pos m:val="top"/>${ctrlPr}</m:barPr>` + el('e', mr('x+y'))), '(x+y)\u0305'],
    ['a bar below', el('bar', el('e', mr('x'))), 'x\u0332'],
    ['a mixed number', mr('3') + frac(mr('1'), mr('2')), '3 1/2'],
    ['a decimal number beside a fraction', mr('F=1.000') + frac(mr('9'), mr('100')) + frac(mr('30'), mr('365')) + mr('=x'), 'F=1.000 9/100 30/365=x'],
    ['a power beside a number', sup(mr('10'), mr('2')) + mr('3'), '10^2 3'],
    ['a compound power beside a letter and a bracketed fraction', sup(mr('x'), mr('n+1')) + mr('y') + sup(mr('a'), mr('2')) + frac(mr('b+c'), mr('2')),
        'x^(n+1) y a^2 (b+c)/2'],
    ['a number before a root', mr('3') + rad(null, mr('x')) + mr('+') + rad(null, mr('y')), '3 √(x)+√(y)'],
    ['a fraction of a mixed number', frac(mr('3') + frac(mr('1'), mr('2')), mr('5')), '(3 1/2)/5'],
    ['text split over runs', mr('F') + mr('=') + mr('A') + mr('B') + delim('', mr('t')) + mr('c'), 'F=AB(t)c'],
    ['a function of a script', sub(mr('A'), mr('i')) + delim('', mr('t')), 'A_i(t)'],
    ['a limit below a bracketed base', el('limLow', el('e', delim('', mr('x'))) + el('lim', mr('n'))), '(x)_n'],
    ['a limit below', func(el('limLow', el('e', mr('lim')) + el('lim', mr('n→∞'))), mr('a')), 'lim_(n→∞) a'],
    ['a limit above', mr('x') + el('limUpp', el('e', mr('=')) + el('lim', mr('def'))) + mr('y'), 'x=^def y'],
    ['scripts before a base', el('sPre', el('sub', mr('6')) + el('sup', mr('14')) + el('e', mr('C'))), '(_6^14)C'],
    ['an equation array in a bracket, without its alignment marks',
        delim(chr('begChr', '{') + chr('endChr', ''), el('eqArr', el('e', mr('x&amp;=1')) + el('e', mr('y&amp;=2')))), '{x=1; y=2'],
    ['an & outside an equation array', mr('A&amp;B'), 'A&B'],
    ['a phantom that is shown', mr('a') + el('phant', el('e', mr('+b'))), 'a+b'],
    ['a matrix with distinct rows and entries',
        el('m', el('mr', el('e', mr('1')) + el('e', mr('2'))) + el('mr', el('e', mr('3')) + el('e', mr('4')))),
        'matrix([1, 2], [3, 4])'],
    ['a binomial coefficient inside parentheses',
        delim('', el('f', '<m:fPr><m:type m:val="noBar"/></m:fPr>' + el('num', mr('5')) + el('den', mr('2')))),
        '(binom(5, 2))'],
    ['nested structures', frac(sup(mr('x'), mr('2')), func(mr('cos'), mr('y'))), '(x^2)/(cos y)']
];

for (const [what, math, linear] of LINEAR_FORMS) {
    test(`${what} is written as ${linear}`, async () => {
        const { content, parsed } = await convertBody(p(oMath(math)));
        assert.equal(content, linear);
        assert.deepEqual(finding(parsed, 'equations').examples, [linear]);
    });
}

test('matrix rows and cells can come from selected compatibility branches', async () => {
    const alternate = (choice, fallback, requires) => '<mc:AlternateContent>' +
        `<mc:Choice Requires="${requires}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback>` +
        '</mc:AlternateContent>';
    const row = (...values) => el('mr', values.map(value => el('e', mr(value))).join(''));
    const math = el('m', alternate(row('ignored'), row('1', '2'), 'unsupported') +
        el('mr', alternate(el('e', mr('3')), el('e', mr('ignored')), 'w') + el('e', mr('4'))));
    const { content, parsed } = await convertBody(p(oMath(math)));
    assert.equal(content, 'matrix([1, 2], [3, 4])');
    assert.deepEqual(finding(parsed, 'equations').examples, [content]);
});

test('runs deleted inside an equation are left out, inserted ones kept', async () => {
    const math = oMath(mr('x') + `<w:del w:id="1" w:author="Y"><m:r><m:t>+1</m:t></m:r></w:del>` +
        `<w:ins w:id="2" w:author="Y"><m:r><m:t>-1</m:t></m:r></w:ins>`);
    const { content } = await convertBody(p(math));
    assert.equal(content, 'x-1');
});

test('an m:oMathPara writes each of its equations on its own line, and reports each one', async () => {
    const { content, parsed } = await convertBody(p(`<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>` +
        oMath(mr('a=b')) + oMath(sup(mr('c'), mr('2'))) + '</m:oMathPara>'));
    assert.equal(content, 'a=b\nc^2');
    assert.deepEqual(finding(parsed, 'equations'), {
        code: 'equations', count: 2, examples: ['a=b', 'c^2'],
        occurrences: [
            { example: 'a=b', location: { kind: 'paragraph', paragraph: 1 } },
            { example: 'c^2', location: { kind: 'paragraph', paragraph: 1 } }
        ]
    });
});

test('the text around an equation keeps its formatting; the equation takes the paragraph\'s, not Cambria Math', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Govde"><w:name w:val="Govde"/>' +
        '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr></w:style>';
    const { doc, content } = await convertBody(
        p(r('Faiz: ', '<w:b/>') + oMath(frac(mr('A'), mr('365'))) + r(' TL', '<w:i/>'), '<w:pStyle w:val="Govde"/>'),
        { styles });
    assert.equal(content, 'Faiz: A/365 TL');
    const pieces = [...doc.querySelectorAll('elements > paragraph > content')]
        .map(piece => ({ text: textOf(piece, content), family: piece.getAttribute('family'), bold: piece.getAttribute('bold'),
            italic: piece.getAttribute('italic') }));
    assert.deepEqual(pieces, [
        { text: 'Faiz: ', family: 'Arial', bold: 'true', italic: null },
        { text: 'A/365', family: 'Arial', bold: null, italic: null },
        { text: ' TL', family: 'Arial', bold: null, italic: 'true' }
    ]);
});

test('a hidden equation is left out and reported as hidden text, not as an equation', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Gizli"><w:name w:val="Gizli"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const { content, parsed } = await convertBody(p(r('Görünür') + oMath(mr('x')), '<w:pStyle w:val="Gizli"/>') + p(r('Son')),
        { styles });
    // The emptied paragraph is written as the generator writes any empty one
    assert.equal(content.replace(/\u200B/g, ''), 'Son');
    assert.equal(finding(parsed, 'equations'), undefined);
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['Görünürx']);
});

// An equation run with its own w:rPr
const mrWith = (text, rPr) => `<m:r><w:rPr>${rPr}</w:rPr><m:t>${text}</m:t></m:r>`;

test('a hidden run inside an equation is left out and reported as hidden text; the rest is written', async () => {
    const { content, parsed } = await convertBody(p(r('Faiz: ') + oMath(mr('A') + mrWith('+gizli', '<w:vanish/>') + mr('/365'))));
    assert.equal(content, 'Faiz: A/365');
    assert.deepEqual(finding(parsed, 'equations').examples, ['A/365']);
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['+gizli']);
});

test('a structure whose runs are all hidden leaves no operator behind', async () => {
    for (const math of [
        frac(mrWith('a', '<w:vanish/>'), mrWith('b', '<w:vanish/>')),
        sup(mrWith('x', '<w:vanish/>'), mrWith('2', '<w:vanish/>')),
        rad(null, mrWith('x', '<w:vanish/>'))
    ]) {
        const { content, parsed } = await convertBody(p(r('Metin') + oMath(math)));
        assert.equal(content, 'Metin');
        assert.equal(finding(parsed, 'equations'), undefined);
        assert.equal(finding(parsed, 'hiddenText').count, 1);
    }
    // The same in a footnote
    const { parsed } = await convertBody(p(r('Faiz') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Oran') + oMath(frac(mrWith('a', '<w:vanish/>'), mrWith('b', '<w:vanish/>')))) }
    });
    assert.equal(parsed.footnotes[1], 'Oran');
    assert.equal(finding(parsed, 'equations'), undefined);
});

test('an equation run hidden through its character style is left out; w:vanish off on a run shows it again', async () => {
    const styles = '<w:style w:type="character" w:styleId="Gizli"><w:name w:val="Gizli"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const { content, parsed } = await convertBody(
        p(oMath(frac(mrWith('x', '<w:rStyle w:val="Gizli"/>') + mr('a'), mrWith('2', '<w:rStyle w:val="Gizli"/><w:vanish w:val="0"/>')))),
        { styles });
    assert.equal(content, 'a/2');
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['x']);
});

test('an equation whose runs are all hidden is left out and reported only as hidden text', async () => {
    const { content, parsed } = await convertBody(p(r('Metin') + oMath(mrWith('x', '<w:vanish/>'))));
    assert.equal(content, 'Metin');
    assert.equal(finding(parsed, 'equations'), undefined);
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['x']);
});

test('a hidden run inside a footnote equation is left out of the note and reported at the reference', async () => {
    const { content, parsed } = await convertBody(p(r('Faiz') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Oran ') + oMath(mr('A') + mrWith('gizli', '<w:vanish/>') + mr('/365'))) }
    });
    assert.ok(content.includes('Oran A/365') && !content.includes('gizli'), JSON.stringify(content));
    assert.equal(parsed.footnotes[1], 'Oran A/365');
    const inNote = { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } };
    assert.deepEqual(finding(parsed, 'hiddenText').occurrences, [{ example: 'gizli', location: inNote }]);
    assert.deepEqual(finding(parsed, 'equations').occurrences, [{ example: 'A/365', location: inNote }]);
});

test('an empty equation placeholder writes nothing and is not reported', async () => {
    const { content, parsed } = await convertBody(p(r('Metin') + oMath(ctrlPr)));
    assert.equal(content, 'Metin');
    assert.deepEqual(plain(parsed.findings), []);
});

test('equations in a table cell, a text box and the default header are written and located there', async () => {
    const { content, parsed } = await convertBody(
        tbl(p(r('Hücre ') + oMath(sup(mr('x'), mr('2'))))) + p(r('Çapa') + textBox(p(oMath(sub(mr('y'), mr('j')))))),
        {
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Üst ') + oMath(mr('z'))) }]
        });
    for (const text of ['Hücre x^2', 'y_j', 'Üst z']) assert.ok(content.includes(text), `${text} in ${JSON.stringify(content)}`);
    assert.deepEqual(finding(parsed, 'equations').occurrences, [
        { example: 'z', location: { kind: 'header' } },
        { example: 'x^2', location: { kind: 'cell', table: 1, row: 1, cell: 1 } },
        { example: 'y_j', location: { kind: 'paragraph', paragraph: 1 } }
    ]);
});

test('a header whose only text is an equation is written', async () => {
    const { content, parsed } = await convertBody(p(r('Gövde')), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(oMath(frac(mr('1'), mr('2')))) }]
    });
    assert.ok(content.includes('1/2'), JSON.stringify(content));
    assert.deepEqual(finding(parsed, 'equations').occurrences, [{ example: '1/2', location: { kind: 'header' } }]);
});

test('an equation in a footnote is written as linear text in the note, and reported at the reference', async () => {
    // Built: the note's own paragraphs carry the equation's linear text, and so does its plain text
    const { content, parsed } = await convertBody(p(r('Faiz') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Oran ') + oMath(frac(mr('A'), mr('365'))) + r(' olarak')) }
    });
    assert.ok(content.includes('Oran A/365 olarak'), JSON.stringify(content));
    assert.equal(parsed.footnotes[1], 'Oran A/365 olarak');
    assert.deepEqual(finding(parsed, 'equations').occurrences, [
        { example: 'A/365', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }
    ]);
});

test('the lines of an equation array are lines of the paragraph, without their alignment marks', async () => {
    const { doc, content } = await convertBody(p(oMath(el('eqArr', el('e', mr('Asıl&amp;=1.000')) + el('e', mr('Faiz&amp;=90'))))));
    assert.equal(content, 'Asıl=1.000\nFaiz=90');
    assert.equal(doc.querySelectorAll('elements > paragraph').length, 1);
    const [, lineBreak] = doc.querySelectorAll('paragraph > content');
    assert.equal(textOf(lineBreak, content), '\n');
});

test('a phantom that isn\'t shown is left out and reported as hidden text', async () => {
    const { content, parsed } = await convertBody(p(oMath(mr('a') + el('phant', `<m:phantPr>${chr('show', '0')}</m:phantPr>` + el('e', mr('gizli'))) + mr('b'))));
    assert.equal(content, 'a b');
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['gizli']);
});

test('a number or word beside an equation in the text doesn\'t run into it', async () => {
    const half = oMath(frac(mr('1'), mr('2')));
    const note = p(footnoteMark + r('Süre 2') + half + r('yıl'));
    const { content } = await convertBody(p(r('Oran 3') + half + r('yıl') + footnoteRef(1)) + p(r('Oran ') + half + r(', ') + half + half + r('.')) + p(r('n') + oMath(mr('x')) + r('y')),
        { footnotes: { 1: note } });
    assert.ok(content.startsWith('Oran 3 1/2 yıl'), content);
    assert.ok(content.includes('Oran 1/2, 1/2 1/2.nxy'), content);
    assert.ok(content.includes('Süre 2 1/2 yıl'), content);
});

test('a displayed equation alone in its paragraph is centered, or where it or the document says', async () => {
    const display = (jc = '') => `<m:oMathPara>${jc && `<m:oMathParaPr>${chr('jc', jc)}</m:oMathParaPr>`}${oMath(mr('x=1'))}</m:oMathPara>`;
    const body = p(display()) + p(display('right'), '<w:jc w:val="center"/>') + p(display('centerGroup'), '<w:ind w:left="720"/>') + display('left') +
        p(oMath(mr('y'))) + p(r('Metin ') + display());
    const alignments = async options => [...(await convertBody(body, options)).doc.querySelectorAll('elements > paragraph')]
        .map(el => el.getAttribute('Alignment'));
    assert.deepEqual(await alignments(), ['1', '2', '1', '0', '0', '0']);
    const settings = `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:mathPr>${chr('defJc', 'left')}</m:mathPr></w:settings>`;
    assert.deepEqual(await alignments({ files: { 'word/settings.xml': settings } }), ['0', '2', '1', '0', '0', '0']);
});

test('an equation between paragraphs, in the body, a cell or a w:ins, is a paragraph of its own', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Önce')) + `<m:oMathPara>${oMath(mr('a=1'))}</m:oMathPara>` + oMath(mr('b=2')) +
        '<w:ins w:id="1" w:author="A">' + oMath(mr('c=3')) + '</w:ins>' + tbl(oMath(mr('d=4')) + p('')) + p(r('Sonra')));
    assert.deepEqual([...doc.querySelectorAll('elements > paragraph')].map(el => textOf(el.firstElementChild, content)), ['Önce', 'a=1', 'b=2', 'c=3', 'Sonra']);
    assert.ok(content.includes('d=4'));
    assert.equal(finding(parsed, 'equations').count, 4);
});

test('an equation between paragraphs is written in a header and a footnote too', async () => {
    const block = value => `<m:oMathPara>${oMath(mr(value))}</m:oMathPara>`;
    const { doc, content } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: block('h=1') }],
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        footnotes: { 1: p(footnoteMark + r('Not')) + block('n=2') }
    });
    assert.equal([...doc.querySelectorAll('header content')].map(el => textOf(el, content)).join(''), 'h=1');
    assert.ok(content.includes('n=2'));
});

test('a base below or above limits is read once, however deep the limits go', async () => {
    const limit = (base, below) => el('limLow', el('e', base) + el('lim', below));
    const hidden = '<m:r><w:rPr><w:vanish/></w:rPr><m:t>gizli</m:t></m:r>';
    const once = await convertBody(p(oMath(limit(hidden + mr('lim'), mr('n')))));
    assert.equal(once.content, 'lim_n');
    assert.deepEqual(finding(once.parsed, 'hiddenText').examples, ['gizli']);
    let nested = mr('ab');
    for (let i = 0; i < 40; i++) nested = limit(nested, mr('k'));
    const { content } = await convertBody(p(oMath(nested)));
    assert.equal(content.replaceAll(/[()]/g, ''), 'ab' + '_k'.repeat(40));
});

test('a line break typed in an equation keeps what is on either side apart', async () => {
    const br = '<m:r><w:br/></m:r>';
    assert.equal((await convertBody(p(oMath(mr('a=1') + br + mr('b=2'))))).content, 'a=1\nb=2');
    assert.equal((await convertBody(p(oMath(frac(mr('a') + br + mr('b'), mr('2')))))).content, '(a b)/2');
    const display = `<m:oMathPara>${oMath(mr('a=1') + br)}${oMath(mr('b=2'))}</m:oMathPara>`;
    assert.equal((await convertBody(p(display))).content, 'a=1\nb=2');
});

// What each run of a document's text is written as: its text, foreground, background and size
const written = ({ doc, content }) => [...doc.querySelectorAll('elements content')].map(piece => [textOf(piece, content),
    ...['foreground', 'background', 'size'].map(name => piece.getAttribute(name))]);
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const TRANSPARENT = `<w14:textFill ${W14}><w14:solidFill><w14:srgbClr w14:val="000000"><w14:alpha w14:val="100000"/></w14:srgbClr></w14:solidFill></w14:textFill>`;
const WHITE = '<w:color w:val="FFFFFF"/>';

test('a hidden line break in an equation is no hidden text, and is a space in the note on some', async () => {
    const hiddenBreak = '<m:r><w:rPr><w:vanish/></w:rPr><w:br/></m:r>';
    const alone = await convertBody(p(oMath(mr('a') + hiddenBreak + mr('b'))));
    assert.equal(alone.content, 'ab');
    assert.equal(finding(alone.parsed, 'hiddenText'), undefined);
    const within = await convertBody(p(oMath(mr('a') + mrWith('x', '<w:vanish/>') + hiddenBreak + mrWith('y', '<w:vanish/>'))));
    assert.deepEqual(finding(within.parsed, 'hiddenText').examples, ['x y']);
});

test('an equation that can\'t be seen in Word stays unseen, and no note quotes it', async () => {
    const cases = [
        ['white', WHITE, ['-1', '-1', '12'], 'sameColorText'],
        ['blacked out', '<w:color w:val="000000"/><w:highlight w:val="black"/>', ['-16777216', '-16777216', '12'], 'sameColorText'],
        ['transparent', TRANSPARENT, ['-1', '-1', '12'], 'sameColorText'],
        ['tiny', '<w:sz w:val="2"/>', [null, null, '1'], 'tinyText']
    ];
    for (const [name, rPr, look, code] of cases) {
        for (const math of [mrWith('Gizli ad', rPr), frac(mrWith('Gizli', rPr), mrWith('ad', rPr))]) {
            const result = await convertBody(p(r('Metin ') + oMath(math) + r(' son')));
            const [text, foreground, background, size] = written(result).find(piece => piece[0].includes('Gizli'));
            assert.match(text, /^Gizli[ /]ad$/, name);
            assert.deepEqual([foreground, size], [look[0], look[2]], name);
            if (name === 'blacked out') assert.equal(background, look[1]);
            assert.equal(finding(result.parsed, code)?.count, 1, name);
            assert.deepEqual([finding(result.parsed, 'equations').count, finding(result.parsed, 'equations').examples], [1, []], name);

            const note = await convertBody(p(r('Metin') + footnoteRef(1)), { footnotes: { 1: p(footnoteMark + r('Oran ') + oMath(math)) } });
            assert.equal(finding(note.parsed, code)?.count, 1, `${name} in a footnote`);
            assert.deepEqual(finding(note.parsed, 'equations').examples, [], `${name} in a footnote`);
        }
    }
});

test('only the unseen part of an equation is, and what is around it is written as before', async () => {
    const result = await convertBody(p(r('Faiz: ') + oMath(mr('3') + frac(mr('a') + mrWith('+gizli', WHITE), mr('365')) + sup(mrWith('x', WHITE), mr('2'))) + r(' TL')));
    assert.equal(result.content.replace(/\n$/, ''), 'Faiz: 3(a+gizli)/365 x^2 TL');
    assert.deepEqual(written(result).filter(([, foreground]) => foreground === '-1').map(([text]) => text), ['+gizli', 'x']);
    assert.deepEqual(finding(result.parsed, 'equations').examples, ['3(a)/365 ^2']);
    assert.equal(finding(result.parsed, 'sameColorText').count, 1);

    // An accent stays with its letter, and a number in a look of its own is still a simple operand
    const parts = await convertBody(p(oMath(el('acc', el('e', mrWith('x', WHITE))) + mr('=') + frac(mrWith('10', WHITE), mr('2')))));
    assert.equal(parts.content.replace(/\n$/, ''), 'x\u0302=10/2');
    assert.deepEqual(written(parts).map(([text]) => text).filter(text => text.trim()), ['x\u0302', '=', '10', '/2']);
});

test('an equation that can be seen keeps the color, background and size of its runs', async () => {
    const dark = '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>';
    const inCell = tbl(p(oMath(mrWith('x+1', WHITE)))).replace('</w:tcPr>', `${dark}</w:tcPr>`);
    for (const body of [inCell, p(oMath(mrWith('x+1', WHITE)), dark), p(oMath(mrWith('x+1', WHITE + dark)))]) {
        const result = await convertBody(body + p(r('Son')));
        assert.equal(written(result).find(([text]) => text === 'x+1')[1], '-1');
        assert.equal(finding(result.parsed, 'sameColorText'), undefined);
        assert.deepEqual(finding(result.parsed, 'equations').examples, ['x+1']);
    }
    const red = await convertBody(p(oMath(frac(mrWith('a', '<w:color w:val="FF0000"/><w:sz w:val="28"/>'), mrWith('b', '<w:color w:val="FF0000"/><w:sz w:val="28"/>')))));
    assert.deepEqual(written(red).find(([text]) => text === 'a/b'), ['a/b', '-65536', null, '14']);

    // White words in a text box with no fill are unseen on the page, and on its picture, which can't be told, written to be read.
    // Neither is quoted, but what can be seen in the equation is
    const inBox = (fill, math) => textBox(p(oMath(math))).replace('<wps:wsp>', `<wps:wsp><wps:spPr>${fill}</wps:spPr>`);
    const boxes = [['<a:noFill/>', 'sameColorText', '-1'], ['<a:blipFill><a:blip r:embed="yok"/></a:blipFill>', 'doubtfulText', null]];
    for (const [fill, code, foreground] of boxes) {
        for (const [math, examples] of [[mrWith('x+1', WHITE), []], [mr('a') + mrWith('x+1', WHITE), ['a']]]) {
            const box = inBox(fill, math);
            for (const result of [await convertBody(p(r('Metin') + box)), await convertBody(p(r('Metin') + footnoteRef(1)), { footnotes: { 1: p(footnoteMark + r('Not') + box) } })]) {
                assert.equal(written(result).find(([text]) => text.trim() === 'x+1')[1], foreground, code);
                assert.equal(finding(result.parsed, code)?.count, 1, code);
                assert.deepEqual(finding(result.parsed, 'equations').examples, examples, code);
                assert.ok(!JSON.stringify(finding(result.parsed, 'textBoxes') || '').includes('x+1'), code);
            }
        }
    }
    // On a dark gradient they can be read, so they are quoted
    const seen = await convertBody(p(inBox('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1F3864"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill>', mrWith('x+1', WHITE))));
    assert.deepEqual(finding(seen.parsed, 'equations').examples, ['x+1']);

    // A run that only breaks the line has no words, so its look says nothing about the operators, nor is a letter in an accent
    for (const rPr of ['', '<w:sz w:val="28"/>']) {
        const breaks = `<m:r><w:rPr>${rPr}</w:rPr><w:br/></m:r>`;
        const hidden = await convertBody(p(oMath(frac(mrWith('a', WHITE), mrWith('b', WHITE)) + breaks + mrWith('c', WHITE))));
        assert.deepEqual(written(hidden).filter(([text]) => text.trim()).map(piece => piece.slice(0, 2)), [['a/b', '-1'], ['c', '-1']]);
        assert.deepEqual(finding(hidden.parsed, 'equations').examples, []);
        assert.equal((await convertBody(p(oMath(mr('a') + el('acc', el('e', breaks)) + mr('b'))))).content, 'a b');
    }

    // A run's automatic color overrides the paragraph's white
    const styles = '<w:style w:type="paragraph" w:styleId="Beyaz"><w:name w:val="Beyaz"/><w:rPr><w:color w:val="FFFFFF"/></w:rPr></w:style>';
    const automatic = await convertBody(p(oMath(mrWith('x', '<w:color w:val="auto"/>')), '<w:pStyle w:val="Beyaz"/>'), { styles });
    assert.equal(written(automatic).find(([text]) => text === 'x')[1], null);
    assert.equal(finding(automatic.parsed, 'sameColorText'), undefined);
});
