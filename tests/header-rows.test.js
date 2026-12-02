const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convert, convertBody, findingSummaries } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

// Repeating header rows (w:trPr/w:tblHeader, Word's Table Properties → Row → Repeat as header row
// at the top of each page). Word repeats the rows from the first row of a table onwards while each
// has w:tblHeader on; they are written as Docs.md's rowType="headerRow" ("Satır"), every other row
// as rowType="dataRow". Word repeats them only for a body table that doesn't float: not for a
// floating table (w:tblpPr), a table nested in a cell, or a table in a text box.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table of rows, each { trPr, cells } (a cell's content) or just its cells; a cell's content is a
// paragraph of that text unless it is markup. One 1500-twip grid column per cell of the first row.
const table = ({ tblPr = '', rows }) => {
    const rowsOf = rows.map(row => Array.isArray(row) ? { trPr: '', cells: row } : row);
    return '<w:tbl>' +
        (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
        `<w:tblGrid>${rowsOf[0].cells.map(() => '<w:gridCol w:w="1500"/>').join('')}</w:tblGrid>` +
        rowsOf.map(({ trPr, cells }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
            `${cells.map(content => `<w:tc>${content.startsWith('<') ? content : p(r(content))}</w:tc>`).join('')}</w:tr>`).join('') +
        '</w:tbl>';
};
const HEADER = '<w:tblHeader/>';
const header = cells => ({ trPr: HEADER, cells });
const deleted = cells => ({ trPr: '<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"/>', cells });
// A floating table's position (Table Properties → Text wrapping: Around)
const FLOATING = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/>';

/** The rowType of each <row> in the document, in document order */
const rowTypes = ({ doc }) => [...doc.querySelectorAll('row')].map(row => row.getAttribute('rowType'));

/** The rowType of each <row> of the outermost <table>s, in document order */
const outerRowTypes = ({ doc }) =>
    [...doc.querySelectorAll('elements > table > row')].map(row => row.getAttribute('rowType'));

test('the issue\'s reproduction: a first row with w:tblHeader is a headerRow, the others dataRows, with no note', async () => {
    const result = await convertBody(table({ rows: [header(['Kalem', 'Tutar']), ['Asıl alacak', '1.000 TL'], ['Faiz', '120 TL']] }));
    assert.deepEqual(rowTypes(result), ['headerRow', 'dataRow', 'dataRow']);
    assert.match(result.xml, /<row rowName="row1" rowType="headerRow">/);
    assert.match(result.xml, /<row rowName="row2" rowType="dataRow">/);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('two leading w:tblHeader rows are both header rows', async () => {
    const result = await convertBody(table({ rows: [header(['Ek']), header(['No']), ['1'], ['2']] }));
    assert.deepEqual(rowTypes(result), ['headerRow', 'headerRow', 'dataRow', 'dataRow']);
});

test('a w:tblHeader row after an ordinary row is a dataRow, as Word doesn\'t repeat it', async () => {
    const later = await convertBody(table({ rows: [['Başlık'], header(['Sonra']), ['Veri']] }));
    assert.deepEqual(rowTypes(later), ['dataRow', 'dataRow', 'dataRow']);
    // The run stops at the first ordinary row, even with more w:tblHeader rows after it
    const broken = await convertBody(table({ rows: [header(['Bir']), ['İki'], header(['Üç']), ['Dört']] }));
    assert.deepEqual(rowTypes(broken), ['headerRow', 'dataRow', 'dataRow', 'dataRow']);
});

test('w:tblHeader is an on/off property: w:val 0, false and off give no header row', async () => {
    for (const val of ['0', 'false', 'off']) {
        const result = await convertBody(table({ rows: [{ trPr: `<w:tblHeader w:val="${val}"/>`, cells: ['Başlık'] }, ['Veri']] }));
        assert.deepEqual(rowTypes(result), ['dataRow', 'dataRow'], val);
    }
    for (const val of ['1', 'true', 'on']) {
        const result = await convertBody(table({ rows: [{ trPr: `<w:tblHeader w:val="${val}"/>`, cells: ['Başlık'] }, ['Veri']] }));
        assert.deepEqual(rowTypes(result), ['headerRow', 'dataRow'], val);
    }
});

test('a first row deleted as a tracked change is left out, and the w:tblHeader row after it is the header', async () => {
    const result = await convertBody(table({ rows: [deleted(['Silinen']), header(['Başlık']), ['Veri']] }));
    assert.deepEqual(rowTypes(result), ['headerRow', 'dataRow']);
    assert.match(result.xml, /<row rowName="row1" rowType="headerRow">/);
    // A deleted header row between two header rows doesn't break the run either: the kept rows are written
    const between = await convertBody(table({ rows: [header(['Bir']), deleted(['Silinen']), header(['İki']), ['Veri']] }));
    assert.deepEqual(rowTypes(between), ['headerRow', 'headerRow', 'dataRow']);
});

test('a floating table (w:tblpPr) writes no headerRow, as Word doesn\'t repeat its header rows', async () => {
    const result = await convertBody(table({ tblPr: FLOATING, rows: [header(['Başlık']), ['Veri']] }));
    assert.deepEqual(rowTypes(result), ['dataRow', 'dataRow']);
});

test('a table nested in a cell writes no headerRow, as Word doesn\'t repeat a nested table\'s header rows', async () => {
    const nested = table({ rows: [header(['İç başlık']), ['İç veri']] });
    const result = await convertBody(table({ rows: [header(['Dış başlık']), [nested]] }));
    assert.deepEqual(outerRowTypes(result), ['headerRow', 'dataRow']);
    assert.deepEqual([...result.doc.querySelectorAll('cell table row')].map(row => row.getAttribute('rowType')),
        ['dataRow', 'dataRow']);
});

test('a table in a text box writes no headerRow, as a text box doesn\'t run onto another page', async () => {
    const box = '<w:r><w:pict><v:shape style="width:200pt;height:100pt"><v:textbox><w:txbxContent>' +
        table({ rows: [header(['Kutu başlığı']), ['Kutu verisi']] }) + p('') +
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>';
    const result = await convertBody(p(r('Önce') + box));
    const types = rowTypes(result);
    assert.ok(types.length > 0, 'the text box table is written');
    assert.ok(types.every(type => type === 'dataRow'), types.join(', '));
});

test('a header row is written exactly as before but for its rowType; tables without w:tblHeader are unchanged', async () => {
    const rows = [['Kalem', 'Tutar'], ['Asıl alacak', '1.000 TL'], ['Faiz', '120 TL']];
    const plainTable = await convertBody(p(r('Önce')) + table({ rows }) + p(r('Sonra')));
    assert.deepEqual(rowTypes(plainTable), ['dataRow', 'dataRow', 'dataRow']);
    const withHeader = await convertBody(p(r('Önce')) + table({ rows: [header(rows[0]), ...rows.slice(1)] }) + p(r('Sonra')));
    assert.equal(withHeader.xml.replace('rowType="headerRow"', 'rowType="dataRow"'), plainTable.xml);
    // Row properties other than w:tblHeader write no headerRow
    const other = await convertBody(p(r('Önce')) +
        table({ rows: [{ trPr: '<w:cantSplit/><w:trHeight w:val="300"/>', cells: rows[0] }, ...rows.slice(1)] }) + p(r('Sonra')));
    assert.equal(other.xml, plainTable.xml);
});

test('a table style\'s header-row formatting still covers the header rows (w:tblStylePr firstRow)', async () => {
    const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
        '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/>' +
        '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>';
    const result = await convertBody(table({
        tblPr: '<w:tblStyle w:val="Grid"/><w:tblLook w:firstRow="1"/>',
        rows: [header(['Bir']), header(['İki']), ['Veri']]
    }), { styles });
    assert.deepEqual(rowTypes(result), ['headerRow', 'headerRow', 'dataRow']);
    const bold = text => [...result.doc.querySelectorAll('content[startOffset]')]
        .find(el => result.content.substr(Number(el.getAttribute('startOffset')), Number(el.getAttribute('length'))) === text)
        .getAttribute('bold');
    assert.deepEqual(['Bir', 'İki', 'Veri'].map(bold), ['true', 'true', null]);
});

test('the petition fixtures: the attached table\'s repeated column titles are its one headerRow', async () => {
    for (const petition of petitions) {
        const result = await convert(await petition.build());
        const types = rowTypes(result);
        if (petition.name === 'ekli tablo dilekçesi') {
            assert.equal(types[0], 'headerRow', petition.name);
            assert.ok(types.slice(1).every(type => type === 'dataRow'), petition.name);
        } else {
            assert.ok(types.every(type => type === 'dataRow'), petition.name);
        }
    }
});
