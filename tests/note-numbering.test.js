const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries, loadConverter } = require('./helpers');

const p = runs => `<w:p>${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const refRun = (kind, id, attributes = '') =>
    `<w:r><w:rPr><w:rStyle w:val="${kind === 'footnote' ? 'Footnote' : 'Endnote'}Reference"/></w:rPr><w:${kind}Reference${attributes} w:id="${id}"/></w:r>`;
const footnoteRef = (id, attributes) => refRun('footnote', id, attributes);
const endnoteRef = (id, attributes) => refRun('endnote', id, attributes);
// Word's Insert Footnote › Custom mark: the reference, then the mark as the next run
const customFootnoteRef = (id, mark) => footnoteRef(id, ' w:customMarkFollows="1"') + r(mark, '<w:rStyle w:val="FootnoteReference"/>');
const customEndnoteRef = (id, mark) => endnoteRef(id, ' w:customMarkFollows="1"') + r(mark, '<w:rStyle w:val="EndnoteReference"/>');
// A note as Word writes it: the automatic mark run and a space, then the text
const noteBody = (kind, text) =>
    p(`<w:r><w:rPr><w:rStyle w:val="${kind === 'footnote' ? 'Footnote' : 'Endnote'}Reference"/></w:rPr><w:${kind}Ref/></w:r>` + r(' ') + r(text));
// A custom-marked note holds its mark as text, in place of the automatic mark
const customNoteBody = (mark, text) => p(r(mark, '<w:rStyle w:val="FootnoteReference"/>') + r(` ${text}`));
const footnotePr = inner => `<w:footnotePr>${inner}</w:footnotePr>`;
const endnotePr = inner => `<w:endnotePr>${inner}</w:endnotePr>`;
const numFmt = value => `<w:numFmt w:val="${value}"/>`;
const numStart = value => `<w:numStart w:val="${value}"/>`;
const SEPARATOR = '────────────────────';

/** The body's superscript note marks, in order */
function bodyMarks(doc, content) {
    return [...doc.querySelectorAll('elements content[superscript="true"]')]
        .map(el => textOf(el, content))
        .filter(text => !text.endsWith('. '));
}

/** The text of each notes-section paragraph, in order: the paragraphs after each separator line */
function notesTexts(doc, content) {
    const result = [];
    let inNotes = false;
    for (const paragraph of doc.querySelectorAll('elements > paragraph')) {
        const text = [...paragraph.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('');
        if (text === SEPARATOR || text === '\n') {
            inNotes = text === SEPARATOR;
            continue;
        }
        if (inNotes) result.push(text);
    }
    return result;
}

const findingCodes = parsed => findingSummaries(parsed.findings).map(finding => finding.code);
const findingOf = (parsed, code) => findingSummaries(parsed.findings).find(finding => finding.code === code);

test('a custom-marked footnote gets no number in the body or the notes, and the next footnote is 1', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Davacı') + customFootnoteRef(1, '*') + r(' ve') + footnoteRef(2)),
        { footnotes: { 1: customNoteBody('*', 'Yıldızlı not'), 2: noteBody('footnote', 'Normal not') } });

    assert.equal(content, `Davacı* ve1\n${SEPARATOR}* Yıldızlı not1. Normal not`);
    assert.deepEqual(notesTexts(doc, content), ['* Yıldızlı not', '1. Normal not']);
    assert.deepEqual(bodyMarks(doc, content), ['1']);
    assert.equal(parsed.elements[0].runs[1].customMark, true);
    assert.equal(parsed.elements[0].runs[4].customMark, undefined, 'an automatic reference is not marked');
    // Both notes still leave their page; nothing else is reported
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'notesMoved', count: 2, examples: ['* Yıldızlı not', 'Normal not'] }]);
});

test('a custom mark in the reference\'s own run, as Word saves it, is written once', async () => {
    const sameRun = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>†</w:t></w:r>';
    const { content } = await convertBody(
        p(r('A') + sameRun + r(' B') + footnoteRef(2) + r(' C') + footnoteRef(3)),
        { footnotes: { 1: customNoteBody('†', 'Hançer'), 2: noteBody('footnote', 'Bir'), 3: noteBody('footnote', 'İki') } });

    assert.equal(content, `A† B1 C2\n${SEPARATOR}† Hançer1. Bir2. İki`);
});

test('customMarkFollows that is off ("0", "false", "off") is an automatic reference', async () => {
    for (const value of ['0', 'false', 'off']) {
        const { content } = await convertBody(
            p(r('A') + footnoteRef(1, ` w:customMarkFollows="${value}"`) + r(' B') + footnoteRef(2)),
            { footnotes: { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki') } });
        assert.equal(content, `A1 B2\n${SEPARATOR}1. Bir2. İki`, value);
    }
    for (const value of ['1', 'true', 'on']) {
        const { content } = await convertBody(
            p(r('A') + footnoteRef(1, ` w:customMarkFollows="${value}"`) + r('*') + r(' B') + footnoteRef(2)),
            { footnotes: { 1: customNoteBody('*', 'Bir'), 2: noteBody('footnote', 'İki') } });
        assert.equal(content, `A* B1\n${SEPARATOR}* Bir1. İki`, value);
    }
});

test('footnotes follow w:footnotePr numFmt and numStart in the final section: lowerRoman from 5 gives v, vi', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('A') + footnoteRef(1) + r(' B') + footnoteRef(2)),
        {
            footnotes: { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki') },
            sectPr: footnotePr(numFmt('lowerRoman') + numStart(5))
        });

    assert.equal(content, `Av Bvi\n${SEPARATOR}v. Birvi. İki`);
    assert.deepEqual(bodyMarks(doc, content), ['v', 'vi']);
    assert.deepEqual(notesTexts(doc, content), ['v. Bir', 'vi. İki']);
    assert.equal(parsed.footnoteFormat, 'lowerRoman');
    assert.equal(parsed.footnoteStart, 5);
    assert.ok(!findingCodes(parsed).includes('noteNumbering'));
});

test('footnote numbering falls back to the settings part, per property, and the final section wins', async () => {
    const twoNotes = p(r('A') + footnoteRef(1) + r(' B') + footnoteRef(2));
    const footnotes = { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki') };
    const cases = [
        [{ settings: footnotePr(numFmt('chicago')) }, ['*', '†']],
        [{ settings: footnotePr(numFmt('upperLetter') + numStart(3)) }, ['C', 'D']],
        [{ sectPr: footnotePr(numFmt('upperRoman')), settings: footnotePr(numFmt('lowerLetter') + numStart(2)) }, ['II', 'III']],
        [{ sectPr: footnotePr(numStart(10)), settings: footnotePr(numStart(4)) }, ['10', '11']],
        [{ sectPr: '<w:pgSz w:w="11906" w:h="16838"/>', settings: footnotePr(numFmt('lowerRoman')) }, ['i', 'ii']]
    ];

    for (const [options, marks] of cases) {
        const { doc, content } = await convertBody(twoNotes, { footnotes, ...options });
        const label = JSON.stringify(options);
        assert.deepEqual(bodyMarks(doc, content), marks, label);
        assert.deepEqual(notesTexts(doc, content), [`${marks[0]}. Bir`, `${marks[1]}. İki`], label);
    }
});

test('endnotes follow w:endnotePr numStart as well as their format, from the final section then settings', async () => {
    const twoNotes = p(r('A') + endnoteRef(1) + r(' B') + endnoteRef(2));
    const endnotes = { 1: noteBody('endnote', 'Bir'), 2: noteBody('endnote', 'İki') };
    const cases = [
        [{ sectPr: endnotePr(numStart(3)) }, ['iii', 'iv']],
        [{ settings: endnotePr(numFmt('decimal') + numStart(12)) }, ['12', '13']],
        [{ sectPr: endnotePr(numFmt('upperLetter')), settings: endnotePr(numStart(26)) }, ['Z', 'AA']],
        [{ sectPr: endnotePr(numFmt('chicago') + numStart(4)) }, ['§', '**']]
    ];

    for (const [options, marks] of cases) {
        const { doc, content, parsed } = await convertBody(twoNotes, { endnotes, ...options });
        const label = JSON.stringify(options);
        assert.deepEqual(bodyMarks(doc, content), marks, label);
        assert.ok(content.endsWith(`${marks[0]}. Bir${marks[1]}. İki`), label);
        assert.ok(!findingCodes(parsed).includes('noteNumbering'), label);
    }
});

test('a custom-marked endnote gets no number and doesn\'t advance the endnote count', async () => {
    const { doc, content } = await convertBody(
        p(r('A') + customEndnoteRef(1, '‡') + r(' B') + endnoteRef(2) + r(' C') + footnoteRef(1)),
        {
            endnotes: { 1: p(r('‡', '<w:rStyle w:val="EndnoteReference"/>') + r(' Özel')), 2: noteBody('endnote', 'Olağan') },
            footnotes: { 1: noteBody('footnote', 'Dipnot') }
        });

    assert.equal(content, `A‡ Bi C1\n${SEPARATOR}1. Dipnot\n${SEPARATOR}‡ Özeli. Olağan`);
    assert.deepEqual(bodyMarks(doc, content), ['i', '1']);
});

test('chicago marks run *, †, ‡, §, then doubled, tripled, for footnotes and endnotes', async () => {
    const generator = new (loadConverter().UdfGenerator)();
    const marks = Array.from({ length: 13 }, (_, index) => generator.formatNoteNumber(index + 1, 'chicago'));
    assert.deepEqual(marks, ['*', '†', '‡', '§', '**', '††', '‡‡', '§§', '***', '†††', '‡‡‡', '§§§', '****']);

    const refs = kind => p(Array.from({ length: 5 }, (_, index) => r(`T${index}`) + refRun(kind, index + 1)).join(''));
    const notes = kind => Object.fromEntries(Array.from({ length: 5 }, (_, index) => [index + 1, noteBody(kind, `N${index}`)]));
    for (const kind of ['footnote', 'endnote']) {
        const { doc, content } = await convertBody(refs(kind), {
            [`${kind}s`]: notes(kind),
            sectPr: (kind === 'footnote' ? footnotePr : endnotePr)(numFmt('chicago'))
        });
        assert.deepEqual(bodyMarks(doc, content), ['*', '†', '‡', '§', '**'], kind);
        assert.deepEqual(notesTexts(doc, content), ['*. N0', '†. N1', '‡. N2', '§. N3', '**. N4'], kind);
    }
});

test('an unsupported note number format is written as decimal, with one document-level noteNumbering finding', async () => {
    const body = p(r('A') + footnoteRef(1) + r(' B') + footnoteRef(2) + r(' C') + endnoteRef(1));
    const footnotes = { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki') };
    const endnotes = { 1: noteBody('endnote', 'Son') };

    const { doc, content, parsed } = await convertBody(body, {
        footnotes, endnotes, sectPr: footnotePr(numFmt('decimalEnclosedCircle') + numStart(3))
    });
    assert.deepEqual(bodyMarks(doc, content), ['3', '4', 'i']);
    assert.equal(parsed.footnoteFormat, 'decimal');
    assert.deepEqual(findingOf(parsed, 'noteNumbering'), { code: 'noteNumbering', count: 1, examples: ['decimalEnclosedCircle'] });
    const [finding] = parsed.findings.filter(item => item.code === 'noteNumbering');
    assert.deepEqual(JSON.parse(JSON.stringify(finding.occurrences)), [{ example: 'decimalEnclosedCircle', location: { kind: 'document' } }]);

    // Both kinds unsupported: still one finding, naming each format once
    const both = await convertBody(body, {
        footnotes, endnotes,
        settings: footnotePr(numFmt('hebrew1')) + endnotePr(numFmt('decimalEnclosedCircle'))
    });
    assert.deepEqual(bodyMarks(both.doc, both.content), ['1', '2', '1']);
    assert.deepEqual(findingOf(both.parsed, 'noteNumbering'), { code: 'noteNumbering', count: 2, examples: ['hebrew1', 'decimalEnclosedCircle'] });
});

test('an unsupported format is not reported when no automatic reference of that kind is converted', async () => {
    const cases = [
        // Only a custom-marked footnote: it shows no number
        [p(r('A') + customFootnoteRef(1, '*')), { footnotes: { 1: customNoteBody('*', 'Bir') } }],
        // No footnote reference at all
        [p(r('A') + endnoteRef(1)), { endnotes: { 1: noteBody('endnote', 'Son') } }],
        // A reference in hidden text, which isn't converted
        [p(r('A') + '<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/></w:r>'), { footnotes: { 1: noteBody('footnote', 'Bir') } }]
    ];
    for (const [body, options] of cases) {
        const { parsed } = await convertBody(body, { ...options, settings: footnotePr(numFmt('decimalEnclosedCircle')) });
        assert.ok(!findingCodes(parsed).includes('noteNumbering'), body);
    }
});

test('a malformed, non-positive or huge numStart is 1', async () => {
    for (const value of ['abc', '0', '-2', '2.5', '', '99999999']) {
        const { content, parsed } = await convertBody(
            p(r('A') + footnoteRef(1) + r(' B') + endnoteRef(1)),
            {
                footnotes: { 1: noteBody('footnote', 'Bir') },
                endnotes: { 1: noteBody('endnote', 'Son') },
                sectPr: footnotePr(numStart(value)) + endnotePr(numStart(value))
            });
        assert.equal(content, `A1 Bi\n${SEPARATOR}1. Bir\n${SEPARATOR}i. Son`, value);
        assert.equal(parsed.footnoteStart, 1, value);
        assert.equal(parsed.endnoteStart, 1, value);
    }
});

test('a document without w:footnotePr, w:numStart or w:customMarkFollows converts as before', async () => {
    const body = p(r('A') + footnoteRef(1) + r(' B') + footnoteRef(2) + r(' C') + endnoteRef(1));
    const options = { footnotes: { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki') }, endnotes: { 1: noteBody('endnote', 'Son') } };
    const plain = await convertBody(body, options);

    assert.equal(plain.content, `A1 B2 Ci\n${SEPARATOR}1. Bir2. İki\n${SEPARATOR}i. Son`);
    assert.equal(plain.parsed.footnoteFormat, 'decimal');
    assert.equal(plain.parsed.footnoteStart, 1);
    assert.equal(plain.parsed.endnoteFormat, 'lowerRoman');
    assert.equal(plain.parsed.endnoteStart, 1);
    assert.ok(plain.parsed.elements[0].runs.every(run => !('customMark' in run)));

    // Word's defaults spelled out give the same file
    const explicit = await convertBody(body, {
        ...options, sectPr: footnotePr(numFmt('decimal') + numStart(1)) + endnotePr(numFmt('lowerRoman') + numStart(1))
    });
    assert.equal(explicit.xml.replace(/<sectPr[\s\S]*?<\/sectPr>/, ''), plain.xml.replace(/<sectPr[\s\S]*?<\/sectPr>/, ''));
    assert.equal(explicit.content, plain.content);
});

test('a custom-marked footnote in a table cell and before a page break writes no number', async () => {
    const cell = inner => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${
        cell(p(r('Hücre') + customFootnoteRef(1, '*')))}</w:tr></w:tbl>`;
    const { doc, content } = await convertBody(
        table + p(r('Sonra') + footnoteRef(2) + '<w:r><w:br w:type="page"/></w:r>' + r('Yeni') + footnoteRef(3)),
        { footnotes: { 1: customNoteBody('*', 'Tabloda'), 2: noteBody('footnote', 'Bir'), 3: noteBody('footnote', 'İki') } });

    const cellTexts = [...doc.querySelectorAll('elements cell [startOffset]')].map(el => textOf(el, content));
    assert.deepEqual(cellTexts, ['Hücre', '*']);
    // The page break flushes the custom-marked note and the first numbered one; the next is 2
    assert.ok(content.endsWith(`Sonra1\n${SEPARATOR}* Tabloda1. BirYeni2\n${SEPARATOR}2. İki`), content);
});

const section = inner => `<w:p><w:pPr><w:sectPr>${inner}</w:sectPr></w:pPr></w:p>`;
const numRestart = value => `<w:numRestart w:val="${value}"/>`;
const NOTES = { 1: noteBody('footnote', 'Bir'), 2: noteBody('footnote', 'İki'), 3: noteBody('footnote', 'Üç') };
const threeSections = (first, second) => p(r('A') + footnoteRef(1)) + section(first) + p(r('B') + footnoteRef(2)) + section(second) + p(r('C') + footnoteRef(3));

test('footnotes that start again in each section do, from the section\'s or the settings\' own properties', async () => {
    const restart = footnotePr(numRestart('eachSect'));
    const own = await convertBody(threeSections(restart, footnotePr(numRestart('eachSect') + numStart(4))), { footnotes: NOTES, sectPr: '' });
    assert.deepEqual(bodyMarks(own.doc, own.content), ['1', '4', '5']);
    assert.deepEqual(notesTexts(own.doc, own.content).filter(text => /^\d/.test(text)), ['1. Bir', '4. İki', '5. Üç']);
    assert.ok(!findingCodes(own.parsed).includes('noteRestarts'));

    const settings = await convertBody(threeSections('', ''), { footnotes: NOTES, settings: restart });
    assert.deepEqual(bodyMarks(settings.doc, settings.content), ['1', '1', '1']);
});

test('footnotes take their own section\'s number format, in a table cell too', async () => {
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(r('A') + footnoteRef(1))}</w:tc></w:tr></w:tbl>`;
    const { doc, content, parsed } = await convertBody(cell + section(footnotePr(numFmt('lowerLetter'))) + p(r('B') + footnoteRef(2)), { footnotes: NOTES });
    assert.deepEqual(bodyMarks(doc, content), ['a', '2']);
    assert.ok(!findingCodes(parsed).includes('noteRestarts'));
});

test('footnotes that start again on each page go on, with one document-level note from the second footnote on', async () => {
    const settings = footnotePr(numRestart('eachPage'));
    const { doc, content, parsed } = await convertBody(p(r('A') + footnoteRef(1) + footnoteRef(2) + footnoteRef(3)), { footnotes: NOTES, settings });
    assert.deepEqual(bodyMarks(doc, content), ['1', '2', '3']);
    const finding = parsed.findings.find(item => item.code === 'noteRestarts');
    assert.deepEqual(JSON.parse(JSON.stringify(finding.occurrences)), [{ example: '', location: { kind: 'document' } }]);

    const single = await convertBody(p(r('A') + footnoteRef(1) + customFootnoteRef(2, '*')), { footnotes: { ...NOTES, 2: customNoteBody('*', 'Not') }, settings });
    assert.ok(!findingCodes(single.parsed).includes('noteRestarts'));
});

test('a first number a later section names without starting again is noted, and the numbers go on', async () => {
    const { doc, content, parsed } = await convertBody(threeSections('', footnotePr(numStart(9))), { footnotes: NOTES });
    assert.deepEqual(bodyMarks(doc, content), ['1', '2', '3']);
    assert.ok(findingCodes(parsed).includes('noteRestarts'));
});
