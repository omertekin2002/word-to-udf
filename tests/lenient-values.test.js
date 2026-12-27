const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, loadConverter } = require('./helpers');

// Attribute values in the forms other programs write: measures with a unit, colors with a "#",
// on/off values with capitals; and values that can't be read, which are ignored

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraphAttrs = ({ doc }, name) => [...doc.querySelectorAll('elements > paragraph')].map(el => el.getAttribute(name));
const firstRun = paragraph => paragraph.runs[0];

test('indents with a unit are read, in every name and layer', async () => {
    const result = await convertBody(
        p(r('Bir'), '<w:ind w:left="2.54cm" w:right="1in"/>') +
        p(r('İki'), '<w:ind w:start="36pt" w:hanging="18pt"/>') +
        p(r('Üç'), '<w:ind w:firstLine="1.25cm"/>') +
        p(r('Dört'), '<w:ind w:left="-0.5in" w:firstLine="1in"/>') +
        p(r('Beş'), '<w:pStyle w:val="Girintili"/><w:ind w:left="bozuk"/>') +
        p(r('Altı'), '<w:ind w:left="720.4" w:firstLine="+360"/>'),
        { styles: '<w:style w:type="paragraph" w:styleId="Girintili"><w:pPr><w:ind w:left="1in"/></w:pPr></w:style>' });
    assert.deepEqual(paragraphAttrs(result, 'LeftIndent').map(Number), [72, 36, 0, 0, 72, 36]);
    assert.deepEqual(paragraphAttrs(result, 'RightIndent').map(Number), [72, 0, 0, 0, 0, 0]);
    assert.deepEqual([...result.parsed.elements].map(el => el.firstLineIndent || 0), [0, -18, 35.4, 36, 0, 18]);
});

test('font sizes with a unit are lengths; plain numbers are half-points', async () => {
    const { parsed } = await convertBody(p(['14pt', '0.5cm', '21', '24.0', '0', '-8', 'büyük']
        .map(size => r('x', `<w:sz w:val="${size}"/>`)).join('')));
    assert.deepEqual([...parsed.elements[0].runs].map(run => run.fontSize), [14, 14.2, 10.5, 12, 12, 12, 12]);
});

test('column widths and line heights with a unit are read', async () => {
    const cell = `<w:tc>${p(r('x'))}</w:tc>`;
    const { doc, parsed } = await convertBody('<w:tbl><w:tblGrid><w:gridCol w:w="5cm"/><w:gridCol w:w="10cm"/></w:tblGrid>' +
        `<w:tr>${cell}${cell}</w:tr></w:tbl>` +
        p(r('Aralık'), '<w:spacing w:line="18pt" w:lineRule="auto"/>'));
    assert.equal(doc.querySelector('table').getAttribute('columnSpans'), '142,283');
    assert.equal(parsed.elements[1].lineSpacing, 1.5);
});

test('colors are read with and without #, and anything else is ignored', async () => {
    const colors = ['FF0000', '#FF0000', ' #0070c0 ', 'red', 'F00', '##FF0000', 'AUTO', ''];
    const { doc, parsed } = await convertBody(p(colors.map(color => r('x', `<w:color w:val="${color}"/>`)).join('')) +
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' + ['#FFFF00', 'none', 'auto', 'DDDDDD'].map(fill =>
        `<w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="${fill}"/></w:tcPr>${p(r('x', `<w:shd w:val="clear" w:fill="${fill}"/>`))}</w:tc></w:tr>`).join('') + '</w:tbl>');
    assert.deepEqual([...parsed.elements[0].runs].map(run => run.color), ['#FF0000', '#FF0000', '#0070C0', ...Array(5).fill(undefined)]);
    assert.deepEqual([...doc.querySelectorAll('cell')].map(cell => cell.getAttribute('fillColor')), ['-256', null, null, '-2236963']);
    assert.deepEqual([...parsed.elements[1].rows].map(row => firstRun(row.cells[0].paragraphs[0]).background), ['#FFFF00', undefined, undefined, '#DDDDDD']);
});

test('an unreadable color leaves the inherited one, and auto overrides it', async () => {
    const { parsed } = await convertBody(['red', 'Auto'].map(color => p(r('x', `<w:color w:val="${color}"/>`), '<w:pStyle w:val="Mavi"/>')).join(''),
        { styles: '<w:style w:type="paragraph" w:styleId="Mavi"><w:rPr><w:color w:val="#0000FF"/></w:rPr></w:style>' });
    assert.deepEqual([...parsed.elements].map(paragraph => firstRun(paragraph).color), ['#0000FF', undefined]);
});

test('on/off values are read whatever their letter case', async () => {
    const { parsed } = await convertBody(p(r('görünür', '<w:vanish w:val="False"/>') + r(' metin', '<w:vanish w:val="FALSE"/>') +
        r(' gizli', '<w:vanish w:val="True"/>')) + p(['False', 'OFF', ' 0 ', 'TRUE', 'on'].map(value => r('x', `<w:b w:val="${value}"/>`)).join('')));
    assert.equal([...parsed.elements[0].runs].map(run => run.text).join(''), 'görünür metin');
    assert.deepEqual([...parsed.elements[1].runs].map(run => run.bold), [false, false, false, true, true]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'hiddenText', count: 1, examples: ['gizli'] }]);
});
