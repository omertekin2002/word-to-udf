/**
 * Text Word draws with something UDF can't give it: the line along an underlined, struck or highlighted
 * tab, which spaces draw instead, and the dark paragraph shading or text box behind light text
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const tab = (rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:tab/></w:r>`;
const U = '<w:u w:val="single"/>';
const WHITE = '<w:color w:val="FFFFFF"/>';
const shaded = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const stops = (...list) => `<w:tabs>${list.map(([val, pos]) => `<w:tab w:val="${val}" w:pos="${pos * 20}"/>`).join('')}</w:tabs>`;
const codes = parsed => findingSummaries(parsed.findings).map(finding => finding.code);

/** The parts of a paragraph as [text, attributes], a tab as '\t' */
function partsOf(paragraph, content) {
    return Array.from(paragraph.children).map(el => {
        const start = Number(el.getAttribute('startOffset'));
        const text = content.slice(start, start + Number(el.getAttribute('length')));
        return [el.tagName === 'tab' ? '\t' : text, el];
    });
}

const paragraphs = doc => Array.from(doc.querySelectorAll('elements paragraph'));
const spacesBeforeTab = parts => parts.filter(([text], i) => /^ +$/.test(text) && (parts[i + 1] || [])[0] === '\t');

test('an underlined, struck or highlighted tab is drawn with spaces in its formatting, before the tab', async () => {
    const cases = [[U, 'underline', 'true'], ['<w:strike/>', 'strikethrough', 'true'], ['<w:highlight w:val="yellow"/>', 'background', '-256']];
    for (const [rPr, attribute, value] of cases) {
        const { doc, content, parsed } = await convertBody(p(r('Ad Soyad:') + tab(rPr) + r('Tarih')));
        const parts = partsOf(paragraphs(doc)[0], content);
        assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), ['Ad Soyad:', ' ', '\t', 'Tarih']);
        assert.equal(parts[1][1].getAttribute(attribute), value);
        // Docs.md gives a <tab> only its font and size
        assert.deepEqual(Array.from(parts[2][1].attributes, a => a.name), ['startOffset', 'length', 'family', 'size']);
        assert.deepEqual(codes(parsed), ['underlinedTabs']);
    }
    const plain = await convertBody(p(r('Ad') + tab() + r('Tarih')));
    assert.deepEqual([plain.content.trim(), codes(plain.parsed)], ['Ad\tTarih', []]);
});

test('the line of underlined tabs fills most of the way to the stop of the last one, and never passes it', async () => {
    const { doc, content } = await convertBody(p(r('İmza:') + tab(U) + tab(U) + r('Tarih'), stops(['left', 200], ['left', 300])));
    const parts = partsOf(paragraphs(doc)[0], content);
    // One line and one tab, not a line for each tab with a gap after it
    assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), ['İmza:', ' ', '\t', 'Tarih']);
    // From about 30 pt past the stop at 200 pt to the one at 300 pt, a space being 3 pt wide
    const line = parts[1][0].length * 3;
    assert.ok(line > 180 && line < 270, `${line}`);
});

/** How wide some letters are at 12 pt in Times New Roman, by which the tests follow a line */
const TNR = { 'Adres:': 32, 'Adresi:': 35.3, 'Vekili:': 33.3 };

/** Where the text after the last tab of a paragraph starts, with default stops 36 pt apart and 3 pt spaces */
function lastColumn(parts, labelWidth) {
    let x = labelWidth;
    for (const [text] of parts.slice(1, parts.map(([part]) => part).lastIndexOf('\t') + 1)) {
        x = text === '\t' ? (Math.floor(x / 36) + 1) * 36 : x + text.length * 3;
    }
    return x;
}

test('a fill-in line of many underlined tabs is one line, in one run or several, at the end of its line or before text', async () => {
    const eight = `<w:r><w:rPr>${U}</w:rPr>${'<w:tab/>'.repeat(8)}</w:r>`;
    for (const tabs of [tab(U).repeat(8), eight]) {
        for (const after of ['', r('(imza)')]) {
            const { doc, content } = await convertBody(p(r('Adres:') + tabs + after));
            const parts = partsOf(paragraphs(doc)[0], content);
            assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), ['Adres:', ' ', '\t', ...(after ? ['(imza)'] : [])]);
            assert.equal(lastColumn(parts, TNR['Adres:']), 8 * 36);
        }
    }
    // Lines with other text, a plain tab or another formatting between them stay apart
    for (const between of [tab(), r('ve'), tab('<w:strike/>')]) {
        const { doc, content } = await convertBody(p(tab(U).repeat(3) + between + tab(U).repeat(3) + r('son')));
        const parts = partsOf(paragraphs(doc)[0], content);
        const lines = spacesBeforeTab(parts).filter(([, el]) => el.getAttribute('underline'));
        assert.equal(lines.length, 2);
    }
});

test('a line of underlined tabs ends at a stop that is centered, right or has a leader', async () => {
    const { doc, content } = await convertBody(p(tab(U).repeat(3) + r('son'), stops(['left', 100], ['right', 200], ['left', 300])));
    const parts = partsOf(paragraphs(doc)[0], content);
    assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), [' ', '\t', ' ', '\t', 'son']);
});

test('the spaces of an underlined tab never push the text after it to the next stop', async () => {
    const interval = { settings: '<w:defaultTabStop w:val="720"/>' };
    // The label ends 4 pt or less before the stop at 36 pt, or about on it
    for (const [label, count, column] of [['Adres:', 1, 36], ['Adres:', 3, 108], ['Adresi:', 1, 36], ['Adresi:', 5, 180], ['Vekili:', 1, 36]]) {
        const { doc, content, parsed } = await convertBody(p(r(label) + tab(U).repeat(count) + r('Kiraz')), interval);
        const parts = partsOf(paragraphs(doc)[0], content);
        assert.equal(lastColumn(parts, TNR[label]), column, `${label} ${count}`);
        // The rest of the line is still in one piece
        if (count > 1) assert.equal(spacesBeforeTab(parts).length, 1);
        assert.deepEqual(codes(parsed), ['underlinedTabs']);
    }
    // With nothing after it on its line, the line matters more: it is drawn, also when text follows a line break
    for (const after of ['', '<w:r><w:br/></w:r>' + r('Kiraz')]) {
        const { doc, content } = await convertBody(p(r('Adres:') + tab(U) + after), interval);
        assert.ok(spacesBeforeTab(partsOf(paragraphs(doc)[0], content))[0][0].length * 3 >= 24);
    }
});

test('the line stays before its stop also where the editor draws each letter a whole number of points wide', async () => {
    // Font, size, a space's width and the labels' widths as Java Swing draws them
    const fonts = [['Times New Roman', 11, 3, [55, 61, 38]], ['Times New Roman', 10, 3, [50, 54, 34]], ['Arial', 10, 3, [58, 60, 37]],
        ['Calibri', 12, 3, [56, 62, 37]], ['Courier New', 10, 6, [78, 84, 54]]];
    for (const [font, size, space, labels] of fonts) {
        const rPr = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="${size * 2}"/>`;
        const { doc, content } = await convertBody(p(['Kapıcı adı : ', ' Görev yeri : ', ' Tarih : '].map(label => r(label, rPr) + tab(rPr + U)).join(''),
            stops(['left', 170], ['left', 340], ['left', 450])));
        const lines = spacesBeforeTab(partsOf(paragraphs(doc)[0], content)).map(([text]) => text.length);
        assert.equal(lines.length, 3, font);
        lines.forEach((count, i) => {
            const [from, stop] = [[0, 170, 340][i] + labels[i], [170, 340, 450][i]];
            assert.ok(from + count * space < stop + 0.1, `${font} ${size}: ${from} + ${count} spaces, stop at ${stop}`);
            // Hardly shorter than it has to be
            assert.ok(from + count * space > stop - 9 - space, `${font} ${size}: ${from} + ${count} spaces, stop at ${stop}`);
        });
    }
    // At 12 pt a Times New Roman space is 3 pt either way
    const { doc, content } = await convertBody(p(r('Kapıcı adı : ') + tab(U), stops(['left', 170])));
    assert.equal(spacesBeforeTab(partsOf(paragraphs(doc)[0], content))[0][0].length, 34);
});

test('spaces after text at a centered or right stop, which would move it, are left out, or few at the end of a line', async () => {
    for (const kind of ['center', 'right']) {
        for (const after of ['', r('Tarih')]) {
            const { doc, content, parsed } = await convertBody(p(tab() + r('İmza:') + tab(U) + after, stops([kind, 150], ['left', 300])));
            const parts = partsOf(paragraphs(doc)[0], content).map(([text]) => text);
            // With nothing after it, a line of 24 pt rather than none
            assert.deepEqual(parts, ['\t', 'İmza:', ...(after ? ['\t', 'Tarih'] : [' '.repeat(8), '\t'])], kind);
            assert.deepEqual(codes(parsed), ['underlinedTabs']);
        }
        // Only the first of a row stands with the text; the rest are drawn
        const row = await convertBody(p(tab() + r('İmza:') + tab(U).repeat(3) + r('Tarih'), stops([kind, 150], ['left', 200], ['left', 300], ['left', 400])));
        const parts = partsOf(paragraphs(row.doc)[0], row.content).map(([text]) => text.trim() || text[0]);
        assert.deepEqual(parts, ['\t', 'İmza:', '\t', ' ', '\t', 'Tarih']);
    }
});

test('the spaces of a row of tabs from a right stop are not aligned at it themselves', async () => {
    const { doc, content } = await convertBody(p(tab() + tab(U).repeat(3) + r('son'), stops(['right', 100], ['left', 200], ['left', 300], ['left', 400])));
    const parts = partsOf(paragraphs(doc)[0], content);
    assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), ['\t', '\t', ' ', '\t', 'son']);
    // From the stop at 200 pt past the one at 300 pt, a space being 3 pt wide
    const line = parts[2][0].length * 3;
    assert.ok(line > 100 && line < 200, `${line}`);
});

test('a tab that may lead to the last stop of the line gets no spaces, which would lead past it', async () => {
    // The label ends about at the last default stop, 432 pt from the margin
    const { doc, content } = await convertBody(p(tab().repeat(11) + r('Adresi:') + tab(U) + r('x')), { settings: '<w:defaultTabStop w:val="720"/>' });
    assert.equal(spacesBeforeTab(partsOf(paragraphs(doc)[0], content)).length, 0);
});

test('text after a right stop has its room left free, and a line with an unclear stop is still drawn', async () => {
    const right = await convertBody(p(tab(U) + r('ABCDEFGHIJ'), stops(['right', 300])));
    const [[line]] = spacesBeforeTab(partsOf(paragraphs(right.doc)[0], right.content));
    assert.ok(line.length * 3 > 180 && line.length * 3 < 240, `${line.length * 3}`);
    // The text wraps, so where the tab stands isn't known
    const wrapped = await convertBody(p(r('uzun bir satır '.repeat(20)) + tab(U) + r('son')));
    assert.equal(spacesBeforeTab(partsOf(paragraphs(wrapped.doc)[0], wrapped.content)).length, 1);
});

test('the spaces after an underlined label never push its value to the next stop', async () => {
    // Widths in points at 12 pt, measured in fonts as wide as Times New Roman and Arial
    const labels = [['DAVACILAR', 'Times New Roman', 70.7], ['DAVALILAR', 'Arial', 66], ['VEKİLLERİ', 'Times New Roman', 62.6], ['KONU', 'Arial', 34.7], ['DAVACI', 'Times New Roman', 49]];
    const interval = 36;
    let drawn = 0;
    for (const [label, font, width] of labels) {
        const rPr = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${U}`;
        const { doc, content } = await convertBody(p(r(label, rPr) + tab(rPr) + r(': Ad Soyad')));
        const spaces = spacesBeforeTab(partsOf(paragraphs(doc)[0], content)).map(([text]) => text.length)[0] || 0;
        const end = width + spaces * 12 * (font === 'Arial' ? 0.278 : 0.25);
        assert.equal(Math.floor(end / interval), Math.floor(width / interval), `${label} ${spaces}`);
        if (spaces > 0) drawn++;
    }
    assert.ok(drawn >= 2);
});

test('a tab with white shading, as in text pasted from a web page, draws nothing', async () => {
    const { content, parsed } = await convertBody(p(r('DAVACI', shaded('FFFFFF')) + tab(shaded('FFFFFF')) + r(': Ad', shaded('FFFFFF'))));
    assert.deepEqual([content.trim(), codes(parsed)], ['DAVACI\t: Ad', []]);
});

test('underlined tabs keep their line in table cells, notes and headers', async () => {
    const line = p(r('İmza') + tab(U));
    const { doc, content, parsed } = await convertBody(
        `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${line}</w:tc><w:tc>${line}</w:tc></w:tr></w:tbl>` +
        p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
            footnotes: { 1: line },
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: line }],
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
        });
    const drawn = Array.from(doc.querySelectorAll('content[underline]')).filter(el => {
        const start = Number(el.getAttribute('startOffset'));
        return /^ +$/.test(content.slice(start, start + Number(el.getAttribute('length')))) && el.nextElementSibling.tagName === 'tab';
    });
    assert.equal(drawn.length, 4);
    assert.equal(parsed.findings.find(finding => finding.code === 'underlinedTabs').count, 4);
});

test('a tab has the font and size of its run', async () => {
    const { doc } = await convertBody(p(r('A', '<w:sz w:val="12"/>') + tab('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="12"/>') + r('B')));
    const el = doc.querySelector('tab');
    assert.deepEqual([el.getAttribute('family'), el.getAttribute('size')], ['Arial', '6']);
});

const TABLE = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p(r('hücre'))}</w:tc></w:tr></w:tbl>`;

/** What is behind a <content>: its own background, else its cell's fill */
const behind = el => el.getAttribute('background') || (el.closest('cell') && el.closest('cell').getAttribute('fillColor'));

test('white text on dark paragraph shading gets that color behind it; readable text gets nothing', async () => {
    const { doc, content } = await convertBody(
        p(r('BAŞLIK', WHITE), shaded('1F3864')) + p(r('Kırmızı', '<w:color w:val="C00000"/>'), shaded('F2F2F2')) + p(r('Beyaz', WHITE)) +
        // A paragraph right before a table isn't written as one, so its shading is behind the letters only
        p(r('Gri', '<w:color w:val="C00000"/>'), shaded('F2F2F2')) + p(r('TABLO', WHITE), shaded('1F3864')) + TABLE);
    const runs = paragraphs(doc).map(paragraph => partsOf(paragraph, content)[0][1]);
    assert.deepEqual(runs.slice(0, 5).map(el => el.getAttribute('background')), [null, null, null, null, '-14731164']);
    // The body's own shaded paragraphs stand in cells with that fill
    assert.deepEqual(runs.slice(0, 5).map(behind), ['-14731164', '-855310', null, '-855310', '-14731164']);
    assert.equal(runs[0].getAttribute('foreground'), '-1');
});

test('white text on dark shading from its style, in a joined paragraph and in a note stays readable', async () => {
    const { doc } = await convertBody(p(r('Stil', WHITE), '<w:pStyle w:val="Koyu"/>') +
        p(r('Bir ', WHITE), `<w:rPr><w:vanish/></w:rPr>${shaded('1F3864')}`.replace(/(<w:rPr>.*<\/w:rPr>)(.*)/, '$2$1')) + p(r('iki')) +
        p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
        styles: `<w:style w:type="paragraph" w:styleId="Koyu"><w:name w:val="Koyu"/><w:pPr>${shaded('000000')}</w:pPr></w:style>`,
        footnotes: { 1: p(r('Dipnot', WHITE), shaded('1F3864')) }
    });
    const white = Array.from(doc.querySelectorAll('content[foreground="-1"]'));
    // The style's and the joined paragraph's shading are cell fills, the note's is behind its letters
    assert.deepEqual(white.map(behind), ['-16777216', '-14731164', '-14731164', '-14731164']);
    assert.deepEqual(white.map(el => el.getAttribute('background')), [null, null, null, '-14731164']);
});

/** A text box holding a paragraph, whose shape has the given properties */
const box = (shape, inner) => p(r('Üst') + `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
    <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${shape}<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>`);
const vmlBox = (attributes, inner) => p(`<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" ${attributes}><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`);

test('white text in a filled text box gets the fill behind it, loses its color when that is unknown, and keeps it on the page', async () => {
    const white = p(r('KUTU', WHITE));
    const cases = [
        [box('<wps:spPr><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></wps:spPr>', white), '-1', '-14731164'],
        [box('<wps:spPr><a:gradFill/></wps:spPr>', white), null, null],
        // No fill, and nothing else drawn: white on the white page in Word too
        [box('<wps:spPr><a:noFill/></wps:spPr>', white), '-1', null],
        [vmlBox('fillcolor="#1f3864 [3204]"', white), '-1', '-14731164'],
        [vmlBox('fillcolor="navy"', white), '-1', '-16777088'],
        [vmlBox('filled="f" fillcolor="navy"', white), '-1', null],
        [p('<w:r><w:pict><v:rect fillcolor="navy" style="position:absolute;width:300pt;height:90pt;z-index:-1"/></w:pict></w:r>') + vmlBox('fillcolor="navy" filled="f"', white), null, null],
        // A white box: white on white in Word too
        [vmlBox('', white), '-1', null]
    ];
    for (const [body, foreground, background] of cases) {
        const { doc, content } = await convertBody(body);
        const run = Array.from(doc.querySelectorAll('elements paragraph > content'))
            .find(el => content.slice(Number(el.getAttribute('startOffset'))).startsWith('KUTU'));
        assert.deepEqual([run.getAttribute('foreground'), run.getAttribute('background')], [foreground, background], body.slice(0, 900));
    }
});

const LIST = level => ({ numbering: `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${level}</w:lvl></w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' });
const NUMBERED = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

test('a list number written as text is as readable on dark shading as the text after it', async () => {
    const item = p(r('Başlık', WHITE), `${NUMBERED}${shaded('1F3864')}`);
    const { doc, content } = await convertBody(item + p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
        ...LIST(`<w:lvlText w:val="MADDE %1:"/><w:rPr>${WHITE}</w:rPr>`), footnotes: { 1: item }
    });
    const markers = paragraphs(doc).flatMap(paragraph => partsOf(paragraph, content)).filter(([text]) => text.startsWith('MADDE'));
    assert.deepEqual(markers.map(([, el]) => [el.getAttribute('foreground'), el.getAttribute('background')]),
        [['-1', '-14731164'], ['-1', '-14731164']]);
});

test('the line of an underlined tab starts after a list number written as text', async () => {
    const { doc, content } = await convertBody(p(r('İmza:') + tab(U), NUMBERED + stops(['left', 200])),
        LIST('<w:lvlText w:val="MADDE %1:"/><w:suff w:val="space"/>'));
    const parts = partsOf(paragraphs(doc)[0], content);
    assert.deepEqual(parts.map(([text]) => text.trim() || text[0]), ['MADDE 1:', 'İmza:', ' ', '\t']);
    // From about 85 pt to 200 pt, a space being 3 pt wide
    const line = parts[2][0].length * 3;
    assert.ok(line > 75 && line < 120, `${line}`);
});

test('the line of an underlined tab ends before its stop where hinting widens the letters before it', async () => {
    // How wide Java draws these labels, in whole points a letter, in fonts as wide as Arial and Times New Roman
    const cases = [
        ['Arial', '<w:sz w:val="20"/>', [['Teslim alan: ', 62], ['T.C. Kimlik No: ', 74], ['İlgili birim: ', 54], ['Tebliğ tarihi: ', 64]]],
        ['Arial', '<w:b/><w:sz w:val="18"/>', [['T.C. Kimlik No: ', 72], ['Taşınmazın bulunduğu ilçe: ', 130]]],
        ['Times New Roman', '<w:b/><w:sz w:val="22"/>', [['Teslim alan: ', 68], ['İlgili birim: ', 65], ['Taşınmazın bulunduğu ilçe: ', 150]]]
    ];
    for (const [font, size, labels] of cases) {
        const rPr = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${size}`;
        for (const [label, width] of labels) {
            const { doc, content } = await convertBody(p(r(label, rPr) + tab(rPr + U) + r(' Tarih:', rPr), stops(['left', 226.8], ['left', 425])));
            const [[line]] = spacesBeforeTab(partsOf(paragraphs(doc)[0], content));
            const end = width + line.length * 3;
            assert.ok(end < 226 && end > 210, `${label} ${font}: ${end}`);
        }
    }
});
