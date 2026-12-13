const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// ECMA-376 names a paragraph's side indents both w:left/w:right and w:start/w:end (17.3.1.12).
// LibreOffice's "Word 2010–365 Document" filter writes the newer names, for paragraphs and for
// paragraph styles. They are read as the left and right indents when w:left/w:right are absent.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const run = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const ind = attrs => `<w:ind ${Object.entries(attrs).map(([name, value]) => `w:${name}="${value}"`).join(' ')}/>`;
const styled = (styleId, runs, pPr = '') => p(runs, `<w:pStyle w:val="${styleId}"/>${pPr}`);
const paragraphStyle = (id, pPr) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:pPr>${pPr}</w:pPr></w:style>`;
const tableStyle = (id, pPr) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:pPr>${pPr}</w:pPr></w:style>`;
const docDefaults = pPr => `<w:docDefaults><w:pPrDefault><w:pPr>${pPr}</w:pPr></w:pPrDefault></w:docDefaults>`;
const tbl = (inner, styleId) => `<w:tbl><w:tblPr><w:tblStyle w:val="${styleId}"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;

/** LeftIndent, RightIndent, FirstLineIndent and TabSet of the one UDF paragraph holding this text */
function indentsOf(doc, content, text) {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    const para = found[0].closest('paragraph');
    return {
        left: para.getAttribute('LeftIndent'),
        right: para.getAttribute('RightIndent'),
        firstLine: para.getAttribute('FirstLineIndent'),
        tabSet: para.getAttribute('TabSet')
    };
}

test('w:start with w:hanging is written exactly as w:left with w:hanging', async () => {
    const { doc, content, parsed } = await convertBody(
        p(run('DAVACI') + TAB + run(': Ahmet'), ind({ left: 720, hanging: 360 })) +
        p(run('DAVALI') + TAB + run(': Mehmet'), ind({ start: 720, hanging: 360 })));

    const expected = { left: '36.0', right: '0.0', firstLine: '-18.0', tabSet: '36.0:0:0,72.0:0:0,108.0:0:0,144.0:0:0,180.0:0:0,216.0:0:0,252.0:0:0,288.0:0:0,324.0:0:0,360.0:0:0,396.0:0:0,432.0:0:0,468.0:0:0,504.0:0:0' };
    assert.deepEqual(indentsOf(doc, content, 'DAVACI'), expected);
    assert.deepEqual(indentsOf(doc, content, 'DAVALI'), expected);
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('w:start, w:end and w:firstLine give the same indents as w:left, w:right and w:firstLine', async () => {
    const { doc, content } = await convertBody(
        p(run('Old names'), ind({ left: 1134, right: 567, firstLine: 709 })) +
        p(run('New names'), ind({ start: 1134, end: 567, firstLine: 709 })));

    const expected = { left: '57.0', right: '28.0', firstLine: '35.0', tabSet: null };
    assert.deepEqual(indentsOf(doc, content, 'Old names'), expected);
    assert.deepEqual(indentsOf(doc, content, 'New names'), expected);
});

test('a paragraph style and the document defaults set indents with w:start and w:end', async () => {
    const { doc, content } = await convertBody(
        styled('Quote', run('From style')) +
        p(run('From defaults')), {
            styles: docDefaults(ind({ start: 283, end: 283 })) + paragraphStyle('Quote', ind({ start: 567, end: 567 }))
        });

    assert.deepEqual(indentsOf(doc, content, 'From style'), { left: '28.0', right: '28.0', firstLine: null, tabSet: null });
    assert.deepEqual(indentsOf(doc, content, 'From defaults'), { left: '14.0', right: '14.0', firstLine: null, tabSet: null });
});

test('a nearer layer overrides an inherited indent whichever name either uses', async () => {
    const { doc, content } = await convertBody(
        styled('StartStyle', run('Left over start'), ind({ left: 1440, right: 720 })) +
        styled('LeftStyle', run('Start over left'), ind({ start: 1440, end: 720 })) +
        styled('StartStyle', run('Start over start'), ind({ start: 360 })) +
        styled('StartStyle', run('Only the right side'), ind({ right: 0 })), {
            styles: paragraphStyle('StartStyle', ind({ start: 567, end: 567 })) +
                paragraphStyle('LeftStyle', ind({ left: 567, right: 567 }))
        });

    assert.deepEqual(indentsOf(doc, content, 'Left over start'), { left: '72.0', right: '36.0', firstLine: null, tabSet: null });
    assert.deepEqual(indentsOf(doc, content, 'Start over left'), { left: '72.0', right: '36.0', firstLine: null, tabSet: null });
    // Each side inherits on its own
    assert.deepEqual(indentsOf(doc, content, 'Start over start'), { left: '18.0', right: '28.0', firstLine: null, tabSet: null });
    assert.deepEqual(indentsOf(doc, content, 'Only the right side'), { left: '28.0', right: '0.0', firstLine: null, tabSet: null });
});

test('on a w:ind carrying both names, w:left and w:right win', async () => {
    const { doc, content } = await convertBody(
        p(run('Both'), ind({ start: 360, left: 1440, end: 360, right: 720 })) +
        p(run('Both, other order'), ind({ left: 1440, start: 360, right: 720, end: 360 })) +
        p(run('Mixed'), ind({ left: 1440, end: 720 })));

    assert.deepEqual(indentsOf(doc, content, 'Both'), { left: '72.0', right: '36.0', firstLine: null, tabSet: null });
    assert.deepEqual(indentsOf(doc, content, 'Both, other order'), { left: '72.0', right: '36.0', firstLine: null, tabSet: null });
    assert.deepEqual(indentsOf(doc, content, 'Mixed'), { left: '72.0', right: '36.0', firstLine: null, tabSet: null });
});

test('a table style that sets w:start indents the paragraphs in its cells', async () => {
    const { doc, content } = await convertBody(
        tbl(p(run('In cell')), 'Indented') +
        tbl(p(run('Own left'), ind({ left: 0 })), 'Indented'), {
            styles: tableStyle('Indented', ind({ start: 720, end: 360, hanging: 360 }))
        });

    assert.deepEqual(indentsOf(doc, content, 'In cell'), { left: '36.0', right: '18.0', firstLine: '-18.0', tabSet: '36.0:0:0' });
    // The paragraph's own w:left overrides the table style's w:start; nothing is left to hang
    assert.deepEqual(indentsOf(doc, content, 'Own left'), { left: '0.0', right: '18.0', firstLine: null, tabSet: null });
});
