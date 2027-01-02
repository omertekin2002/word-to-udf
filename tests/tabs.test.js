const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const run = text => `<w:r><w:t>${text}</w:t></w:r>`;
const tabs = (...stops) => `<w:tabs>${stops.join('')}</w:tabs>`;
const tab = (val, pos, leader) => `<w:tab w:val="${val}" w:pos="${pos}"${leader ? ` w:leader="${leader}"` : ''}/>`;
const styled = (styleId, runs, pPr = '') => p(runs, `<w:pStyle w:val="${styleId}"/>${pPr}`);
const paragraphStyle = (id, { basedOn, pPr = '' } = {}) =>
    `<w:style w:type="paragraph" w:styleId="${id}">` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') +
    (pPr ? `<w:pPr>${pPr}</w:pPr>` : '') + '</w:style>';

/** The TabSet attribute of the paragraph holding exactly this text (null when absent) */
function tabSetOf(doc, content, text) {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0].closest('paragraph').getAttribute('TabSet');
}

test('left stops become TabSet positions in points, to one decimal', async () => {
    const { doc, content } = await convertBody(
        p(run('Party'), tabs(tab('left', 1985), tab('left', 2268))));

    // 1985 / 20 = 99.25 -> 99.3; 2268 / 20 = 113.4
    assert.equal(tabSetOf(doc, content, 'Party'), '99.3:0:0,113.4:0:0');
});

test('stop alignments and leaders map to the documented codes', async () => {
    const cases = [
        [tab('right', 1440, 'dot'), '72.0:2:1'],
        [tab('center', 1440), '72.0:1:0'],
        [tab('decimal', 1440, 'hyphen'), '72.0:3:2'],
        [tab('end', 1440), '72.0:2:0'],
        [tab('start', 1440), '72.0:0:0'],
        [tab('num', 1440), '72.0:0:0'],
        [tab('left', 1440, 'middleDot'), '72.0:0:1'],
        // No code of their own: dashed, so a signature or fill-in line still shows
        [tab('left', 1440, 'underscore'), '72.0:0:2'],
        [tab('left', 1440, 'heavy'), '72.0:0:2'],
        [tab('left', 1440, 'none'), '72.0:0:0']
    ];
    const { doc, content } = await convertBody(
        cases.map(([stop], i) => p(run(`Case ${i}`), tabs(stop))).join(''));

    cases.forEach(([stop, expected], i) => assert.equal(tabSetOf(doc, content, `Case ${i}`), expected, stop));
});

test('stops from a paragraph style and its w:basedOn parent both apply', async () => {
    const { doc, content, parsed } = await convertBody(
        styled('Child', run('Styled')) + p(run('Unstyled')), {
            styles: paragraphStyle('Base', { pPr: tabs(tab('left', 720)) }) +
                paragraphStyle('Child', { basedOn: 'Base', pPr: tabs(tab('right', 9000, 'dot')) })
        });

    assert.equal(tabSetOf(doc, content, 'Styled'), '36.0:0:0,450.0:2:1');
    assert.equal(tabSetOf(doc, content, 'Unstyled'), null);
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.elements[0].tabStops)), [
        { position: 36, alignment: 0, leader: 0 },
        { position: 450, alignment: 2, leader: 1 }
    ]);
    assert.equal(parsed.elements[0].tabs, undefined, 'the raw tab operations are not exposed');
});

test('stops from w:docDefaults apply under the style and the paragraph', async () => {
    const { doc, content } = await convertBody(
        styled('Styled', run('Both'), tabs(tab('left', 2880))), {
            styles: '<w:docDefaults><w:pPrDefault><w:pPr>' + tabs(tab('left', 360)) + '</w:pPr></w:pPrDefault></w:docDefaults>' +
                paragraphStyle('Styled', { pPr: tabs(tab('center', 1440)) })
        });

    assert.equal(tabSetOf(doc, content, 'Both'), '18.0:0:0,72.0:1:0,144.0:0:0');
});

test('a clear stop removes the inherited stop at its position, along the chain and on the paragraph', async () => {
    const { doc, content } = await convertBody(
        styled('Child', run('Cleared one'), tabs(tab('clear', 720))) +
        styled('Child', run('Cleared all'), tabs(tab('clear', 720), tab('clear', 2880))) +
        styled('Child', run('Clear elsewhere'), tabs(tab('clear', 1000))), {
            styles: paragraphStyle('Base', { pPr: tabs(tab('left', 720), tab('left', 1440)) }) +
                paragraphStyle('Child', { basedOn: 'Base', pPr: tabs(tab('clear', 1440), tab('right', 2880)) })
        });

    assert.equal(tabSetOf(doc, content, 'Cleared one'), '144.0:2:0');
    assert.equal(tabSetOf(doc, content, 'Cleared all'), null, 'no stops left: no TabSet');
    assert.equal(tabSetOf(doc, content, 'Clear elsewhere'), '36.0:0:0,144.0:2:0');
});

test('a clear or a bar stop one twip from an inherited stop leaves that stop in place', async () => {
    // 1441 and 1442 twips are 72.05 and 72.1 points: different stops, though both are written as 72.1
    const { doc, content } = await convertBody(
        styled('Styled', run('Clear beside'), tabs(tab('clear', 1441))) +
        styled('Styled', run('Clear on it'), tabs(tab('clear', 1442))) +
        styled('Styled', run('Stop on it'), tabs(tab('right', 1442, 'dot'))) +
        styled('Styled', run('Bar beside'), tabs(tab('bar', 1441))) +
        styled('Styled', run('Bar on it'), tabs(tab('bar', 1442))), {
            styles: paragraphStyle('Styled', { pPr: tabs(tab('left', 1442)) })
        });

    assert.equal(tabSetOf(doc, content, 'Clear beside'), '72.1:0:0');
    assert.equal(tabSetOf(doc, content, 'Clear on it'), null);
    assert.equal(tabSetOf(doc, content, 'Stop on it'), '72.1:2:1');
    assert.equal(tabSetOf(doc, content, 'Bar beside'), '72.1:0:0');
    assert.equal(tabSetOf(doc, content, 'Bar on it'), null);
});

test('two stops left at the same written position become one: the first in position order', async () => {
    // 1441 and 1442 twips are both written as 72.1, and 1439 and 1440 both as 72.0. TabSet has
    // no meaning for two stops at one position, so only the stop a tab reaches first is written.
    const { doc, content, parsed } = await convertBody(
        styled('Upper', run('Paragraph stop first'), tabs(tab('right', 1441, 'dot'))) +
        styled('Lower', run('Style stop first'), tabs(tab('right', 1442, 'dot'))) +
        p(run('Listed backwards'), tabs(tab('center', 1440), tab('decimal', 1439, 'hyphen'), tab('left', 720))) +
        p(run('Two pairs'), tabs(tab('left', 1443), tab('center', 1442), tab('right', 1441), tab('left', 1444))) +
        p(run('A twip apart, two tenths'), tabs(tab('left', 1440), tab('right', 1441))), {
            styles: paragraphStyle('Upper', { pPr: tabs(tab('left', 1442)) }) +
                paragraphStyle('Lower', { pPr: tabs(tab('left', 1441)) })
        });

    assert.equal(tabSetOf(doc, content, 'Paragraph stop first'), '72.1:2:1');
    assert.equal(tabSetOf(doc, content, 'Style stop first'), '72.1:0:0');
    assert.equal(tabSetOf(doc, content, 'Listed backwards'), '36.0:0:0,72.0:3:2');
    // 1441, 1442, 1443 and 1444 twips are 72.05, 72.1, 72.15 and 72.2 points
    assert.equal(tabSetOf(doc, content, 'Two pairs'), '72.1:2:0,72.2:0:0');
    assert.equal(tabSetOf(doc, content, 'A twip apart, two tenths'), '72.0:0:0,72.1:2:0');
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.elements[0].tabStops)), [{ position: 72.1, alignment: 2, leader: 1 }]);

    // No paragraph is written with a repeated position
    for (const paragraph of doc.querySelectorAll('elements paragraph[TabSet]')) {
        const positions = paragraph.getAttribute('TabSet').split(',').map(stop => stop.split(':')[0]);
        assert.equal(new Set(positions).size, positions.length, paragraph.getAttribute('TabSet'));
    }
});

test('a clear, a stop or a bar stop removes the stop at the same position written in another unit', async () => {
    // The same lengths, which convert to different floating-point numbers of points:
    // 432 twips is 21.6 but 0.3in is 21.599999999999998, and 7200 twips is 360 but 127mm is 360.00000000000006
    const equal = [[432, '0.3in'], [7200, '127mm'], [9360, '16.51cm'], [264, '1.1pc'], ['0.6in', '43.2pt'], ['0.3in', 432]];
    const body = equal.map(([inherited, own], i) =>
        styled(`S${i}`, run(`Clear ${i}`), tabs(tab('clear', own))) +
        styled(`S${i}`, run(`Stop ${i}`), tabs(tab('right', own, 'dot'))) +
        styled(`S${i}`, run(`Bar ${i}`), tabs(tab('bar', own))) +
        styled(`S${i}`, run(`Inherited ${i}`))).join('');
    const { doc, content } = await convertBody(body, {
        styles: equal.map(([inherited], i) => paragraphStyle(`S${i}`, { pPr: tabs(tab('left', inherited)) })).join('')
    });

    equal.forEach(([inherited, own], i) => {
        const written = tabSetOf(doc, content, `Inherited ${i}`);
        assert.match(written, /^\d+\.\d:0:0$/, `${inherited}`);
        assert.equal(tabSetOf(doc, content, `Clear ${i}`), null, `clear at ${own} over a stop at ${inherited}`);
        assert.equal(tabSetOf(doc, content, `Stop ${i}`), written.replace(':0:0', ':2:1'), `stop at ${own} over a stop at ${inherited}`);
        assert.equal(tabSetOf(doc, content, `Bar ${i}`), null, `bar at ${own} over a stop at ${inherited}`);
    });
});

test('stops the paragraph adds merge with the inherited ones in position order', async () => {
    const { doc, content } = await convertBody(
        styled('Styled', run('Merged'), tabs(tab('left', 1440), tab('right', 360), tab('center', 2880))), {
            styles: paragraphStyle('Styled', { pPr: tabs(tab('left', 720), tab('left', 2880)) })
        });

    // The paragraph's center stop at 2880 replaces the style's left stop there
    assert.equal(tabSetOf(doc, content, 'Merged'), '18.0:2:0,36.0:0:0,72.0:0:0,144.0:1:0');
});

test('bar stops replace inherited text stops from defaults and styles without restoring them', async () => {
    const { doc, content, parsed } = await convertBody(
        p(run('Default replaced'), tabs(tab('bar', 720))) +
        styled('Base', run('Style replaced'), tabs(tab('bar', 1440))) +
        styled('BarDefault', run('Style bar')) +
        styled('BarChild', run('Child bar')), {
            styles: '<w:docDefaults><w:pPrDefault><w:pPr>' + tabs(tab('right', 720, 'dot')) +
                '</w:pPr></w:pPrDefault></w:docDefaults>' +
                paragraphStyle('Base', { pPr: tabs(tab('center', 1440)) }) +
                paragraphStyle('BarDefault', { pPr: tabs(tab('bar', 720)) }) +
                paragraphStyle('BarChild', { basedOn: 'Base', pPr: tabs(tab('bar', 1440)) })
        });

    assert.equal(tabSetOf(doc, content, 'Default replaced'), null);
    assert.equal(tabSetOf(doc, content, 'Style replaced'), '36.0:2:1');
    assert.equal(tabSetOf(doc, content, 'Style bar'), null);
    assert.equal(tabSetOf(doc, content, 'Child bar'), '36.0:2:1');
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'tabStops', count: 4, examples: ['Default replaced', 'Style replaced', 'Style bar'] }
    ]);
});

test('a later normal stop replaces an inherited bar, while a clear removes it', async () => {
    const { doc, content, parsed } = await convertBody(
        styled('Bar', run('Normal override'), tabs(tab('center', 720, 'hyphen'))) +
        styled('Bar', run('Clear override'), tabs(tab('clear', 720))) +
        styled('Normal', run('Child normal')), {
            styles: '<w:docDefaults><w:pPrDefault><w:pPr>' + tabs(tab('right', 720, 'dot')) +
                '</w:pPr></w:pPrDefault></w:docDefaults>' +
                paragraphStyle('Bar', { pPr: tabs(tab('bar', 720)) }) +
                paragraphStyle('Normal', { basedOn: 'Bar', pPr: tabs(tab('left', 720)) })
        });

    assert.equal(tabSetOf(doc, content, 'Normal override'), '36.0:1:2');
    assert.equal(tabSetOf(doc, content, 'Clear override'), null);
    assert.equal(tabSetOf(doc, content, 'Child normal'), '36.0:0:0');
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('bar stops and stops with an unreadable or negative position are left out', async () => {
    const { doc, content } = await convertBody(
        p(run('Mixed'), tabs(tab('bar', 720), tab('left', 'abc'), tab('left', -360), tab('left', 1440),
            '<w:tab w:val="left"/>', tab('bogus', 2000))) +
        p(run('Only dropped'), tabs(tab('bar', 720), tab('left', -360), tab('left', 'x'))) +
        p(run('Empty tabs'), tabs()));

    assert.equal(tabSetOf(doc, content, 'Mixed'), '72.0:0:0');
    assert.equal(tabSetOf(doc, content, 'Only dropped'), null);
    assert.equal(tabSetOf(doc, content, 'Empty tabs'), null);
});

test('a position with a unit is converted to points', async () => {
    const { doc, content } = await convertBody(p(run('Inches'), tabs(tab('left', '1in'), tab('left', '2.5cm'))));
    assert.equal(tabSetOf(doc, content, 'Inches'), '70.9:0:0,72.0:0:0');
});

test('paragraphs in table cells carry their tab stops', async () => {
    const { doc, content } = await convertBody(
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
        p(run('In cell'), tabs(tab('right', 3600, 'dot'))) +
        '</w:tc></w:tr></w:tbl>');

    const para = [...doc.querySelectorAll('elements cell paragraph')]
        .find(el => [...el.querySelectorAll('content')].some(c => textOf(c, content) === 'In cell'));
    assert.ok(para, 'the cell paragraph is written');
    assert.equal(para.getAttribute('TabSet'), '180.0:2:1');
});

test('a paragraph split by a page break keeps its stops on both parts', async () => {
    const { doc, content } = await convertBody(
        p(run('Before') + '<w:r><w:br w:type="page"/></w:r>' + run('After'), tabs(tab('left', 720))));

    assert.equal(tabSetOf(doc, content, 'Before'), '36.0:0:0');
    assert.equal(tabSetOf(doc, content, 'After'), '36.0:0:0');
});

test('a reused parser does not carry style tab stops into the next document', async () => {
    const { loadConverter, buildDocx } = require('./helpers');
    const { DocxParser } = loadConverter();
    const parser = new DocxParser();

    const first = await parser.parse(await buildDocx(styled('Styled', run('A')),
        { styles: paragraphStyle('Styled', { pPr: tabs(tab('left', 720)) }) }));
    assert.equal(first.elements[0].tabStops.length, 1);

    const second = await parser.parse(await buildDocx(styled('Styled', run('B'))));
    assert.equal(second.elements[0].tabStops, undefined);
});

// Word's default tab stops (w:defaultTabStop in word/settings.xml)

const TAB_RUN = '<w:r><w:tab/></w:r>';
const settingsWith = defaultTabStop => (defaultTabStop === undefined ? '' : `<w:defaultTabStop w:val="${defaultTabStop}"/>`);
// A4 with 2.5 cm margins on every side, as Word writes them (1417 twips): the text is 453.6 pt wide
const A4_25CM = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>';
/** Left stops without a leader at each multiple of interval (points) from first up to last */
function defaultStops(interval, first, last) {
    const stops = [];
    for (let k = first; k <= last; k++) stops.push(`${(Math.round(k * interval * 10) / 10).toFixed(1)}:0:0`);
    return stops.join(',');
}

test('a paragraph with a tab and no stops of its own gets Word\'s default stops, every w:defaultTabStop up to the text width', async () => {
    const { doc, content, parsed } = await convertBody(
        p(run('DAVACI') + TAB_RUN + TAB_RUN + run(': Ali')),
        { settings: settingsWith(708), sectPr: A4_25CM });

    assert.equal(parsed.defaultTabStop, 35.4);
    // 708 twips = 35.4 pt; 12 × 35.4 = 424.8 is the last before 453.6 (13 × 35.4 = 460.2)
    const tabSet = tabSetOf(doc, content, 'DAVACI');
    assert.equal(tabSet, defaultStops(35.4, 1, 12));
    assert.ok(tabSet.startsWith('35.4:0:0,70.8:0:0,106.2:0:0,'), tabSet);
    assert.ok(Number(tabSet.split(',').at(-1).split(':')[0]) <= 453.5);
});

test('default stops follow the paragraph\'s last stop: none at or left of it', async () => {
    const { doc, content } = await convertBody(
        p(run('A') + TAB_RUN + run('B') + TAB_RUN + run('C'), tabs(tab('left', 1985))),
        { settings: settingsWith(708), sectPr: A4_25CM });

    // 1985 twips = 99.3 pt: the default stops at 35.4 and 70.8 are left of it and not written
    assert.equal(tabSetOf(doc, content, 'A'), `99.3:0:0,${defaultStops(35.4, 3, 12)}`);
    assert.ok(tabSetOf(doc, content, 'A').startsWith('99.3:0:0,106.2:0:0,141.6:0:0,'));
});

test('a hanging paragraph\'s implied stop is the default stop at the same place, written once', async () => {
    const { doc, content } = await convertBody(
        p(run('1-') + TAB_RUN + run('x') + TAB_RUN + run('y'), '<w:ind w:left="708" w:hanging="708"/>'),
        { settings: settingsWith(708), sectPr: A4_25CM });

    assert.equal(tabSetOf(doc, content, '1-'), defaultStops(35.4, 1, 12));
});

test('a missing, zero, negative, unreadable or sub-twip w:defaultTabStop is Word\'s 720 twips; a universal measure is read', async () => {
    const cases = [[undefined, 36], ['0', 36], ['-5', 36], ['abc', 36], ['', 36], ['0.01pt', 36], ['720', 36], ['1.25cm', 1.25 / 2.54 * 72]];
    for (const [value, interval] of cases) {
        const options = { sectPr: A4_25CM };
        if (value !== undefined) options.settings = settingsWith(value);
        const { doc, content, parsed } = await convertBody(p(run('Ad') + TAB_RUN + run('Ali')), options);
        assert.ok(Math.abs(parsed.defaultTabStop - interval) < 1e-9, `${value}: ${parsed.defaultTabStop}`);
        const last = Math.floor(453.6 / interval + 1e-9);
        assert.equal(tabSetOf(doc, content, 'Ad'), defaultStops(interval, 1, last), String(value));
    }
    // Without a settings part at all
    const { doc, content } = await convertBody(p(run('Ad') + TAB_RUN + run('Ali')), { sectPr: A4_25CM });
    assert.ok(tabSetOf(doc, content, 'Ad').startsWith('36.0:0:0,72.0:0:0,'));
});

test('a paragraph with no tab gets no default stops: no TabSet, or only its own', async () => {
    const { doc, content } = await convertBody(
        p(run('Plain')) + p(run('Own stop'), tabs(tab('left', 1985))) + p(run('Tabbed') + TAB_RUN + run('x')),
        { settings: settingsWith(708), sectPr: A4_25CM });

    assert.equal(tabSetOf(doc, content, 'Plain'), null);
    assert.equal(tabSetOf(doc, content, 'Own stop'), '99.3:0:0');
    assert.equal(tabSetOf(doc, content, 'Tabbed'), defaultStops(35.4, 1, 12));
});

test('a paragraph whose own stop is at or past the text width gets no default stops', async () => {
    const { doc, content } = await convertBody(
        p(run('At') + TAB_RUN + run('x'), tabs(tab('right', 9072))) + p(run('Past') + TAB_RUN + run('x'), tabs(tab('left', 9300))),
        { settings: settingsWith(708), sectPr: A4_25CM });

    // 9072 twips = 453.6 pt, the text width itself, written just before it; 9300 = 465 pt, past it
    assert.equal(tabSetOf(doc, content, 'At'), '452.5:2:0');
    assert.equal(tabSetOf(doc, content, 'Past'), '465.0:0:0');
});

test('a stop at the right edge of the text is written just before it, so that what ends there fits on the line', async () => {
    // The text is 453.58 pt wide, a hair less than 9072 twips, and an editor may drop the fraction
    const { doc, content } = await convertBody(
        p(run('Kenar') + TAB_RUN + run('x'), tabs(tab('left', 2000), tab('right', 9072))) +
        p(run('Az önce') + TAB_RUN + run('x'), tabs(tab('decimal', 9050))) +
        p(run('Girintili') + TAB_RUN + run('x'), `<w:ind w:right="720"/>${tabs(tab('right', 8352))}`) +
        p(run('Önce') + TAB_RUN + run('x'), tabs(tab('right', 9000))) +
        p(run('Taşan') + TAB_RUN + run('x'), tabs(tab('right', 9360))) +
        p(run('Yakın') + TAB_RUN + run('x'), tabs(tab('left', 9052), tab('right', 9072))),
        { settings: settingsWith(20000), sectPr: A4_25CM });

    assert.equal(tabSetOf(doc, content, 'Kenar'), '100.0:0:0,452.5:2:0');
    assert.equal(tabSetOf(doc, content, 'Az önce'), '452.5:3:0');
    assert.equal(tabSetOf(doc, content, 'Girintili'), '416.5:2:0');
    // Farther before the edge they stay, and so does one with another stop just before it
    assert.equal(tabSetOf(doc, content, 'Önce'), '450.0:2:0');
    assert.equal(tabSetOf(doc, content, 'Taşan'), '452.5:2:0');
    assert.equal(tabSetOf(doc, content, 'Yakın'), '452.6:0:0,453.6:2:0');
});

test('a right or centered stop past the edge that text stands at is written inside it, so that the line doesn\'t wrap', async () => {
    const line = (stops, ...parts) => p(parts.map(part => run(part)).join(TAB_RUN), tabs(stops));
    const long = 'Davacı vekili olarak duruşma gününün taraflara bildirilmesini talep ederiz, gereği saygıyla arz olunur.';
    const { doc, content } = await convertBody(
        // The Header style of Word's English template
        line(tab('center', 4680) + tab('right', 9360), 'Üst', 'orta', 'sağ') +
        line(tab('right', 9360, 'dot'), 'Az', '45.000,00 TL') +
        line(tab('right', 9172), 'Beş', 'x') +
        line(tab('center', 9360), 'Orta', 'imza') +
        line(tab('center', 8800), 'Yarı', 'Avukat Ali Veli') +
        line(tab('center', 4680) + tab('right', 9360), 'Boş', 'x') +
        line(tab('left', 9360), 'Sol', 'x') +
        line(tab('right', 9360), 'Uzun', long) +
        line(tab('right', 9400) + tab('right', 9800), 'İki', 'x', 'y') +
        p(run('Çift') + run(long) + run(long) + TAB_RUN + run('x'), tabs(tab('right', 9360))),
        { settings: settingsWith(20000), sectPr: A4_25CM });

    assert.equal(tabSetOf(doc, content, 'Üst'), '234.0:1:0,452.5:2:0');
    assert.equal(tabSetOf(doc, content, 'Az'), '452.5:2:1');
    assert.equal(tabSetOf(doc, content, 'Beş'), '452.5:2:0');
    // A centered text has half its width after its stop
    for (const [name, least] of [['Orta', 435], ['Yarı', 400]]) {
        const [, position, alignment] = /^([\d.]+):(\d)/.exec(tabSetOf(doc, content, name));
        assert.equal(alignment, '1', name);
        assert.ok(position > least && position < 445, `${name}: ${position}`);
    }
    // A stop no text stands at, a left one and one whose text has no room before the edge stay
    assert.equal(tabSetOf(doc, content, 'Boş'), '234.0:1:0,468.0:2:0');
    assert.equal(tabSetOf(doc, content, 'Sol'), '468.0:0:0');
    assert.equal(tabSetOf(doc, content, 'Uzun'), '468.0:2:0');
    // The second of two would stand on the first
    assert.equal(tabSetOf(doc, content, 'İki'), '452.5:2:0,490.0:2:0');
    // Where the text before it wraps, which place the tab starts from isn't known
    assert.equal(tabSetOf(doc, content, 'Çift'), '452.5:2:0');
});

test('a line whose last tab leads to a stop past its right indent is written without that indent', async () => {
    const line = (text, end, indent = 720) => p(run(text) + TAB_RUN + run(end), `<w:ind w:right="${indent}"/>${tabs(tab('right', 9072, 'dot'))}`);
    const long = 'Davacı vekili olarak duruşma gününün taraflara bildirilmesini ';
    const { doc, content } = await convertBody(
        line('Giriş', '3') + line(long + long, '4') + line('Kısa', '5', 0) +
        p(run('İçeride') + TAB_RUN + run('x'), `<w:ind w:right="720"/>${tabs(tab('right', 6000))}`),
        { settings: settingsWith(20000), sectPr: A4_25CM });
    const written = Array.from(doc.querySelectorAll('elements paragraph'), el => [el.getAttribute('RightIndent'), el.getAttribute('TabSet')]);
    // A text that wraps needs its indent, so its stop is moved to that
    assert.deepEqual(written, [['0.0', '452.5:2:1'], ['36.0', '416.5:2:1'], ['0.0', '452.5:2:1'], ['36.0', '300.0:2:0']]);
    assert.ok(content.includes('Giriş\t3'));
});

test('a Turkish amount at a decimal stop is written at a right stop where it ends, so that its comma stands at the stop', async () => {
    const TIMES = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>';
    const text = (value, rPr = '') => `<w:r><w:rPr>${rPr || TIMES}</w:rPr><w:t xml:space="preserve">${value}</w:t></w:r>`;
    const amounts = async (stops, ...values) => {
        const { doc, content } = await convertBody(values.map((value, i) =>
            p(run(`Satır ${i}`) + TAB_RUN + (value.startsWith('<') ? value : text(value)), tabs(stops))).join(''),
        { settings: settingsWith(20000), sectPr: A4_25CM });
        return values.map((value, i) => tabSetOf(doc, content, `Satır ${i}`));
    };
    const stop = tab('decimal', 6000, 'dot');
    // ,40 is 1.25 em wide in Times New Roman, 15 pt at 12 pt, and " TL" 1.472 em
    assert.deepEqual(await amounts(stop, '92,40', '4.462,08', '1.250.000,00', '1.250', '4.462,08 TL', text('4.46') + text('2,08')),
        ['315.0:2:1', '315.0:2:1', '315.0:2:1', '300.0:2:1', '332.7:2:1', '315.0:2:1']);
    // An English amount, also without its decimals, a date, a clause number and words stay as they were
    const kept = ['1,250.00', '1,250', '92.50', '28.12.2026', '5. madde', 'Tutar', '10,5 ve 20,5'];
    assert.deepEqual(await amounts(stop, ...kept), kept.map(() => '300.0:3:1'));
    // The same decimals are as wide in every amount, so they line up in a font whose widths are only guessed too
    const [small, large] = await amounts(stop, ...['92,40 TL', '1.250.000,00 TL'].map(value => text(value, '<w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/>')));
    assert.equal(small, large);
    assert.match(small, /^33\d\.\d:2:1$/);
    // A stop whose amounts end at different distances stays too, and so does one with another stop in the way
    const lines = text('4.462,08') + '<w:r><w:br/><w:t>B</w:t><w:tab/></w:r>';
    assert.deepEqual(await amounts(stop, lines + text('92,40'), lines + text('92,40 TL')), ['315.0:2:1', '300.0:3:1']);
    assert.deepEqual(await amounts(stop + tab('left', 6200), '92,40'), ['300.0:3:1,310.0:0:0']);
    // Each stop by the amount at it
    assert.deepEqual(await amounts(tab('decimal', 3000) + tab('decimal', 6000), text('4.462,08') + TAB_RUN + text('92,4')), ['165.0:2:0,309.0:2:0']);
});

test('default stops come after the place an amount at a decimal stop ends', async () => {
    const { doc, content } = await convertBody(p(run('Tutar') + TAB_RUN + run('4.462,08'), tabs(tab('decimal', 6900))),
        { settings: settingsWith(708), sectPr: A4_25CM });
    // 345 pt, with a default stop at 354 before the amount's end
    assert.equal(tabSetOf(doc, content, 'Tutar'), '360.0:2:0,389.4:0:0,424.8:0:0');
});

test('in a table cell the edge is the cell\'s, also with default stops past it', async () => {
    const cell = '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
        `<w:tc>${p(run('İmza') + '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r>', tabs(tab('left', 3784)))}</w:tc>` +
        `<w:tc>${p(run('Tutar') + TAB_RUN + run('x'), tabs(tab('right', 3784)))}</w:tc></w:tr></w:tbl>`;
    const { doc, content } = await convertBody(cell + p(run('Son')), { settings: settingsWith(708), sectPr: A4_25CM });

    // 4000 twips less the cell's side margins are 189.2 pt
    assert.match(tabSetOf(doc, content, 'İmza'), /^188\.5:0:0,/);
    assert.match(tabSetOf(doc, content, 'Tutar'), /^188\.5:2:0,/);
});

test('a default stop exactly at the text width is written, just before it', async () => {
    // 595.3 - 2 × 81.65 = 432.0 pt of text, 12 × 36
    const sectPr = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1633" w:bottom="1417" w:left="1633"/>';
    const { doc, content } = await convertBody(p(run('Ad') + TAB_RUN + run('Ali')), { settings: settingsWith(720), sectPr });

    assert.equal(tabSetOf(doc, content, 'Ad'), `${defaultStops(36, 1, 11)},431.5:0:0`);
});

test('a default stop just past a paragraph\'s own stop is written: only the implied hanging stop absorbs one', async () => {
    const { doc, content } = await convertBody(
        p(run('Own') + TAB_RUN + run('x'), tabs(tab('left', 2120))),
        { settings: settingsWith(708), sectPr: A4_25CM });

    // 2120 twips = 106.0 pt; Word's default stop at 106.2 still follows it
    assert.equal(tabSetOf(doc, content, 'Own'), `106.0:0:0,${defaultStops(35.4, 3, 12)}`);
});

test('a tiny default tab interval is written at its multiples of at least 5 points, so the stops stay few', async () => {
    const { doc, content } = await convertBody(p(run('Ad') + TAB_RUN + run('Ali')), { settings: settingsWith(1), sectPr: A4_25CM });

    const positions = tabSetOf(doc, content, 'Ad').split(',').map(stop => Number(stop.split(':')[0]));
    assert.equal(positions.length, 90);
    assert.deepEqual(positions.slice(0, 4), [5, 10, 15, 20]);
    assert.equal(positions.at(-1), 450);

    // 3 pt: every other stop, still one of Word's; 5 pt, all of them
    for (const [twips, step] of [[60, 6], [100, 5]]) {
        const result = await convertBody(p(run('Ad') + TAB_RUN + run('Ali')), { settings: settingsWith(twips), sectPr: A4_25CM });
        assert.equal(tabSetOf(result.doc, result.content, 'Ad'), defaultStops(step, 1, Math.floor(453.6 / step)), `${twips} twips`);
    }
});

test('a tab at the start of an indented line goes to the next stop, not to the one the line starts at', async () => {
    const cases = [
        ['<w:ind w:firstLine="708"/>', { first: 35.4 }],
        ['<w:ind w:left="708"/>', { left: 35.4 }],
        ['<w:ind w:left="2124"/>', { left: 106.2 }],
        ['<w:ind w:left="850" w:firstLine="566"/>', { left: 42.5, first: 28.3 }],
        [tabs(tab('left', 2268), tab('left', 4000)) + '<w:ind w:left="2268"/>', { left: 113.4 }],
        [tabs(tab('left', 708), tab('left', 1985)) + '<w:jc w:val="both"/><w:ind w:firstLine="708"/>', { first: 35.4 }]
    ];
    const { doc, content } = await convertBody(cases.map(([pPr], i) => p(TAB_RUN + run(`Satır ${i}`), pPr)).join(''),
        { settings: settingsWith(708), sectPr: A4_25CM });

    cases.forEach(([pPr, { left = 0, first = 0 }], i) => {
        const el = [...doc.querySelectorAll('elements content[startOffset]')].find(item => textOf(item, content) === `Satır ${i}`);
        const para = el.closest('paragraph');
        const number = name => Number(para.getAttribute(name) || 0);
        assert.deepEqual([number('LeftIndent'), number('FirstLineIndent')], [left, first], pPr);
        // No stop lies between where Word starts the line and a stop's width further on
        const start = Math.round((left + first) * 10) / 10;
        const next = para.getAttribute('TabSet').split(',').map(stop => parseFloat(stop)).find(position => position > start);
        assert.ok(next - start > 20, `${pPr}: ${start} to ${next}`);
    });
});

test('the text width follows the written margins and orientation', async () => {
    const narrow = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="2835" w:bottom="1417" w:left="2835"/>';
    const landscape = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/>';
    const body = p(run('Ad') + TAB_RUN + run('Ali'));
    const settings = settingsWith(720);

    // 595.3 - 2 × 141.75 = 311.8: the last default stop is 288
    let result = await convertBody(body, { settings, sectPr: narrow });
    assert.equal(tabSetOf(result.doc, result.content, 'Ad'), defaultStops(36, 1, 8));
    // 841.9 - 2 × 70.85 = 700.2: the last is 684
    result = await convertBody(body, { settings, sectPr: landscape });
    assert.equal(tabSetOf(result.doc, result.content, 'Ad'), defaultStops(36, 1, 19));
    // No w:sectPr: an inch on each side, 451.3 pt of text
    result = await convertBody(body, { settings });
    assert.equal(tabSetOf(result.doc, result.content, 'Ad'), defaultStops(36, 1, 12));
});

test('paragraphs with a tab in table cells, headers, footers and notes get default stops the same way', async () => {
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(run('Üst') + TAB_RUN + run('x')) };
    const footer = { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(run('Alt') + TAB_RUN + run('x')) };
    const references = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { doc, content } = await convertBody(
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
        p(run('Hücre') + TAB_RUN + run('x')) + p(run('Hücre düz')) +
        '</w:tc></w:tr></w:tbl>' +
        p(run('Gövde') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(run('Son') + '<w:r><w:endnoteReference w:id="1"/></w:r>'), {
            settings: settingsWith(708),
            sectPr: references + A4_25CM,
            parts: [header, footer],
            footnotes: { 1: p(run('Dipnot') + TAB_RUN + run('x')) },
            endnotes: { 1: p(run('Sonnot') + TAB_RUN + run('x'), tabs(tab('left', 1985))) }
        });

    const expected = defaultStops(35.4, 1, 12);
    for (const text of ['Hücre', 'Üst', 'Alt', 'Dipnot']) assert.equal(tabSetOf(doc, content, text), expected, text);
    assert.equal(tabSetOf(doc, content, 'Sonnot'), `99.3:0:0,${defaultStops(35.4, 3, 12)}`);
    assert.equal(tabSetOf(doc, content, 'Hücre düz'), null);
    assert.ok(doc.querySelector('header paragraph[TabSet]') && doc.querySelector('footer paragraph[TabSet]'));
});

test('a paragraph split by a page break gets default stops only on the part that holds a tab', async () => {
    const { doc, content } = await convertBody(
        p(run('Before') + TAB_RUN + run('x') + '<w:r><w:br w:type="page"/></w:r>' + run('After'), tabs(tab('left', 720))),
        { settings: settingsWith(720), sectPr: A4_25CM });

    assert.equal(tabSetOf(doc, content, 'Before'), `36.0:0:0,${defaultStops(36, 2, 12)}`);
    assert.equal(tabSetOf(doc, content, 'After'), '36.0:0:0');
});

test('in a whole petition only the paragraphs that hold a tab change, and only in their TabSet', async () => {
    const { petitions } = require('./fixtures/petitions');
    const { loadConverter, buildDocx } = require('./helpers');
    const { DocxParser, UdfGenerator } = loadConverter();
    let changed = 0;
    for (const petition of petitions) {
        const parsed = await new DocxParser().parse(await buildDocx(petition.body, petition.options));
        const withDefaults = new UdfGenerator();
        await withDefaults.generate(parsed);
        const without = new UdfGenerator();
        without.withDefaultTabStops = stops => stops;
        await without.generate(parsed);

        const paragraphs = xml => xml.match(/<paragraph [^>]*>.*?<\/paragraph>/gs);
        const before = paragraphs(without.xml);
        const after = paragraphs(withDefaults.xml);
        assert.equal(after.length, before.length, petition.name);
        assert.equal(withDefaults.xml.replace(/ TabSet="[^"]*"/g, ''), without.xml.replace(/ TabSet="[^"]*"/g, ''), petition.name);
        before.forEach((paragraph, i) => {
            if (paragraph.includes('<tab ')) {
                const tabSet = xml => (/ TabSet="([^"]*)"/.exec(xml) || [])[1] || '';
                assert.ok(tabSet(after[i]).startsWith(tabSet(paragraph)), `${petition.name}: ${tabSet(after[i])}`);
                if (after[i] !== paragraph) changed++;
            } else {
                assert.equal(after[i], paragraph, petition.name);
            }
        });
    }
    assert.ok(changed > 0, 'the party blocks gain default stops');
});
