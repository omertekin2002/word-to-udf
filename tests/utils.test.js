const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const context = vm.createContext({});
vm.runInContext(fs.readFileSync(path.resolve(__dirname, '..', 'js', 'utils.js'), 'utf8'), context,
    { filename: 'js/utils.js' });
const { toUdfFilename, verticalMerges, childElement, childElements } = context;
const { DOMParser } = new (require('jsdom').JSDOM)('').window;

test('toUdfFilename replaces only a trailing .docx, in any case', () => {
    const cases = {
        'a.docx': 'a.udf',
        'A.DOCX': 'A.udf',
        'a.Docx': 'a.udf',
        'taslak.docx.son.docx': 'taslak.docx.son.udf',
        'dilekçe 2026.docx': 'dilekçe 2026.udf',
        '.docx': 'document.udf',
        '.DOCX': 'document.udf',
        'dilekçe.pdf': 'dilekçe.udf',
        'TARAMA.PDF': 'TARAMA.udf',
        'ek.pdf.docx': 'ek.pdf.udf'
    };
    for (const [input, expected] of Object.entries(cases)) {
        assert.equal(toUdfFilename(input), expected, input);
    }
});

test('verticalMerges joins a continuation after w:gridBefore to the cell above it in the same grid column', () => {
    const start = { vMergeStart: true };
    const continuation = { vMergeContinue: true };
    const table = {
        rows: [
            { cells: [{}, start] },
            // Leaves the left column out: its one cell is in the right column, under start
            { gridBefore: 1, cells: [continuation] },
            // Without gridBefore the same cell is in the left column, where nothing is merged
            { cells: [{ vMergeContinue: true }, {}] }
        ]
    };
    const merges = verticalMerges(table).map(row => row.map(({ joinsAbove, joinsBelow, first }) =>
        ({ joinsAbove, joinsBelow, first: first === start })));
    assert.deepEqual(JSON.parse(JSON.stringify(merges)), [
        [{ joinsAbove: false, joinsBelow: false, first: false }, { joinsAbove: false, joinsBelow: true, first: true }],
        [{ joinsAbove: true, joinsBelow: false, first: true }],
        [{ joinsAbove: false, joinsBelow: false, first: false }, { joinsAbove: false, joinsBelow: false, first: false }]
    ]);
});

/** Load utils.js with the given globals, e.g. a fake requestAnimationFrame */
function utilsWith(globals) {
    const sandbox = vm.createContext({ setTimeout, ...globals });
    vm.runInContext(fs.readFileSync(path.resolve(__dirname, '..', 'js', 'utils.js'), 'utf8'), sandbox,
        { filename: 'js/utils.js' });
    return sandbox;
}

test('nextFrame continues after the next animation frame, not before it', async () => {
    const frames = [];
    const { nextFrame } = utilsWith({ requestAnimationFrame: callback => frames.push(callback) });
    let resolved = false;
    const waiting = nextFrame().then(() => { resolved = true; });

    await new Promise(resolve => setTimeout(resolve, 10));
    assert.equal(resolved, false, 'still waiting for the frame');
    assert.equal(frames.length, 1);
    frames[0](0);
    await waiting;
    assert.equal(resolved, true);
});

test('nextFrame falls back to a timer without requestAnimationFrame, or when frames are paused', async () => {
    const { nextFrame: withoutFrames } = utilsWith({});
    await withoutFrames();

    // A hidden tab runs no animation frames; the conversion must not stall there
    const paused = utilsWith({ requestAnimationFrame: () => {} });
    const started = Date.now();
    await paused.nextFrame();
    assert.ok(Date.now() - started >= vm.runInContext('NEXT_FRAME_FALLBACK_MS', paused) - 5);
});

test('childElement finds the first matching child, as childElements does, without listing every child', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const doc = new DOMParser().parseFromString(`<w:tbl xmlns:w="${W}" xmlns:x="urn:x"><x:tblPr/>` +
        '<w:tblPr><w:a/></w:tblPr><w:tr/><w:tblPr/><w:tr/></w:tbl>', 'application/xml');
    const tbl = doc.documentElement;
    for (const [localName, namespace] of [['tblPr'], ['tr'], ['tblPr', 'urn:x'], ['missing'], [undefined], [undefined, 'urn:x']]) {
        assert.equal(childElement(tbl, localName, namespace), childElements(tbl, localName, namespace)[0] || null,
            `${localName} in ${namespace || 'Word ML'}`);
    }
    assert.equal(childElement(tbl, 'tblPr').firstElementChild.localName, 'a');
    // Asked once per run or row, listing all of a long paragraph's or table's children each time made it quadratic
    Object.defineProperty(tbl, 'children', { get() { throw new Error('childElement listed every child'); } });
    assert.equal(childElement(tbl, 'tr').localName, 'tr');
});

test('cdata writes text an XML reader reads back at the same length, carriage returns included', () => {
    for (const [text, read] of [['a\r\nb', 'a \nb'], ['a\rb\r', 'a\nb\n'], ['\r\r\n', '\n \n'], ['a]]>\rb', 'a]]>\nb']]) {
        const written = new DOMParser().parseFromString(`<c>${context.cdata(text)}</c>`, 'text/xml').documentElement.textContent;
        assert.equal(written, read);
        assert.equal(written.length, text.length);
    }
});
