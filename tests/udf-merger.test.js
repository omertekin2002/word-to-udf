const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { loadConverter, buildDocx, convertBody, assertOffsetsInBounds, declareSize, textOf } = require('./helpers');

// Merging .udf files: pools one after another, offsets moved along, the first file's page setup,
// header and footer kept, and everything else reported

const escape = text => text.replace(/&/g, '&amp;').replace(/"/g, '&quot;');

/**
 * A UDF's content.xml whose elements point at their own text. `header`, `body` and `footer` are
 * lists of paragraph texts; a body entry can also be raw XML with {text} for a run pointing at it.
 */
function udfXml({ header = null, body = [], footer = null, format = '1.8', properties = null, styles = '', attributes = {}, extra = '' }) {
    let pool = '';
    const run = (text, more = '') => {
        const start = pool.length;
        pool += text;
        return `<content startOffset="${start}" length="${text.length}"${more} />`;
    };
    const paragraph = text => {
        const xml = `<paragraph Alignment="0"${attributes.paragraph || ''}>${run(text, attributes.run || '')}</paragraph>`;
        pool += '\n';
        return xml;
    };
    const write = entry => (entry.startsWith('<') ? entry.replace(/\{([^}]*)\}/g, (match, text) => run(text)) : paragraph(entry));
    const headerXml = header ? `<header>${header.map(write).join('')}</header>` : '';
    const bodyXml = body.map(write).join('');
    const footerXml = footer ? `<footer>${footer.map(write).join('')}</footer>` : '';
    return `<?xml version="1.0" encoding="UTF-8" ?>\n<template format_id="${format}"><content><![CDATA[${pool}]]></content>` +
        `<properties>${properties || '<pageFormat mediaSizeName="1" leftMargin="70.9" rightMargin="70.9" topMargin="70.9" bottomMargin="70.9" paperOrientation="1" />'}</properties>` +
        `<elements resolver="hvl-default">${headerXml}${bodyXml}${footerXml}</elements><styles>${styles}</styles>${extra}</template>`;
}

/** A .udf file as the browser gives it, with the parts beside content.xml in `others` */
async function udfFile(name, xml, others = {}) {
    const zip = new JSZip();
    zip.file('content.xml', xml);
    for (const [part, data] of Object.entries(others)) zip.file(part, data);
    return Object.assign(await zip.generateAsync({ type: 'nodebuffer' }), { name });
}

async function merge(files, options) {
    const { UdfMerger, parseXml } = loadConverter();
    const { blob, xml, findings } = await new UdfMerger().merge(files, options);
    const zip = await JSZip.loadAsync(Buffer.from(await blob.arrayBuffer()));
    assert.deepEqual(Object.keys(zip.files), ['content.xml']);
    assert.equal(await zip.file('content.xml').async('string'), xml);
    const doc = parseXml(xml);
    assert.equal(doc.getElementsByTagName('parsererror').length, 0);
    const result = { doc, xml, content: doc.querySelector('content').textContent, findings: JSON.parse(JSON.stringify(findings)) };
    assertOffsetsInBounds(result);
    return result;
}

const children = doc => Array.from(doc.querySelector('elements').children, element => element.tagName);
const runs = ({ doc, content }, selector = 'elements paragraph > content') => Array.from(doc.querySelectorAll(selector), run => textOf(run, content));

test('the files follow each other in order, each on a new page, and every run keeps its text', async () => {
    const result = await merge([
        await udfFile('dava.udf', udfXml({ body: ['Birinci belge', 'ikinci satırı'] })),
        await udfFile('ek-1.udf', udfXml({ body: ['Ek bir'] })),
        await udfFile('ek-2.udf', udfXml({ body: ['Ek iki', 'son'] }))
    ]);
    assert.deepEqual(runs(result), ['Birinci belge', 'ikinci satırı', 'Ek bir', 'Ek iki', 'son']);
    assert.deepEqual(children(result.doc), ['paragraph', 'paragraph', 'page-break', 'paragraph', 'page-break', 'paragraph', 'paragraph']);
    assert.equal(result.content, 'Birinci belge\nikinci satırı\nEk bir\nEk iki\nson\n');
    assert.deepEqual(result.findings, []);
});

test('without page breaks the files run on, still as separate paragraphs', async () => {
    const noFeed = udfXml({ body: ['<paragraph>{Bir}</paragraph>'] });
    const result = await merge([await udfFile('a.udf', noFeed), await udfFile('b.udf', noFeed)], { pageBreaks: false });
    assert.deepEqual(children(result.doc), ['paragraph', 'paragraph']);
    assert.equal(result.content, 'Bir\nBir');
    assert.deepEqual(runs(result), ['Bir', 'Bir']);
});

test('a file that already ends or starts with a page break gets no second one', async () => {
    const result = await merge([
        await udfFile('a.udf', udfXml({ body: ['Bir', '<page-break />'] })),
        await udfFile('b.udf', udfXml({ body: ['İki'] })),
        await udfFile('c.udf', udfXml({ body: ['<page-break />', 'Üç'] }))
    ]);
    assert.deepEqual(children(result.doc), ['paragraph', 'page-break', 'paragraph', 'page-break', 'paragraph']);
});

test('the first file\'s header, footer and page setup are the document\'s; the others\' are dropped and reported', async () => {
    const wide = '<pageFormat mediaSizeName="1" leftMargin="42.5" rightMargin="42.5" topMargin="70.9" bottomMargin="70.9" paperOrientation="1" />';
    const result = await merge([
        await udfFile('a.udf', udfXml({ header: ['Büro A'], body: ['Gövde A'], footer: ['Alt A'] })),
        await udfFile('b.udf', udfXml({ header: ['Büro B'], body: ['Gövde B'], footer: ['Alt B'], properties: wide })),
        await udfFile('c.udf', udfXml({ header: ['Büro A'], body: ['Gövde C'], footer: ['Alt A'] }))
    ]);
    assert.deepEqual(children(result.doc), ['header', 'paragraph', 'page-break', 'paragraph', 'page-break', 'paragraph', 'footer']);
    assert.deepEqual(runs(result), ['Büro A', 'Gövde A', 'Gövde B', 'Gövde C', 'Alt A']);
    assert.doesNotMatch(result.content, /Büro B|Alt B/, 'dropped text isn\'t left behind unseen');
    assert.equal(result.doc.querySelector('pageFormat').getAttribute('leftMargin'), '70.9');
    assert.deepEqual(result.findings, [{ code: 'mergeHeaders', files: ['b.udf'] }, { code: 'mergePageSetup', files: ['b.udf'] }]);
});

test('page numbers only one of the files has are reported with its footer', async () => {
    const plain = udfXml({ header: [], body: ['Gövde'], footer: ['Alt'] });
    const numbered = plain.replace('<footer', '<footer pageNumber-spec="BSP32_40" pageNumber-fontSize="12"');
    assert.notEqual(plain, numbered);
    for (const [first, second, expected] of [
        [plain, numbered, [{ code: 'mergeHeaders', files: ['b.udf'] }]], [numbered, plain, [{ code: 'mergeHeaders', files: ['b.udf'] }]], [numbered, numbered, []]
    ]) {
        const result = await merge([await udfFile('a.udf', first), await udfFile('b.udf', second)]);
        assert.deepEqual(result.findings, expected);
    }
});

test('tables, pictures and elements this converter doesn\'t know are moved as they are', async () => {
    const body = ['Önce', '<table tableName="T" columnCount="1" customAttribute="x"><row rowName="r"><cell>' +
        '<paragraph>{Hücre &amp; metin}<image imageData="iVBO" startOffset="0" length="0" /></paragraph></cell></row></table>',
        '<paragraph><field fieldName="ad" startOffset="0" length="4" /><unknown note="kalsın" /></paragraph>'];
    // The image and field point at real text too
    const source = udfXml({ body });
    const result = await merge([await udfFile('a.udf', udfXml({ body: ['İlk'] })), await udfFile('b.udf', source)]);
    const table = result.doc.querySelector('table');
    assert.equal(table.getAttribute('customAttribute'), 'x');
    assert.equal(result.doc.querySelector('unknown').getAttribute('note'), 'kalsın');
    assert.equal(textOf(result.doc.querySelector('field'), result.content), 'Önce');
    assert.equal(result.doc.querySelector('image').getAttribute('startOffset'), '4', 'moved past "İlk" and its line break');
    assert.equal(result.doc.querySelector('image').getAttribute('imageData'), 'iVBO');
});

test('text that looks like markup, and "]]>", survive', async () => {
    const text = 'a < b && c ]]> son';
    const { cdata } = { cdata: value => value.replace(/]]>/g, ']]]]><![CDATA[>') };
    const xml = udfXml({ body: [text] });
    const file = await udfFile('b.udf', xml.replace(`<![CDATA[${text}`, `<![CDATA[${cdata(text)}`));
    const result = await merge([await udfFile('a.udf', udfXml({ body: ['Bir'] })), file]);
    assert.deepEqual(runs(result), ['Bir', text]);
});

test('lists of different files don\'t go on counting from each other', async () => {
    const list = id => `<paragraph Numbered="true" ListId="${id}" ListLevel="1">{madde}</paragraph>`;
    const result = await merge([
        await udfFile('a.udf', udfXml({ body: [list(1), list(1), list(2)] })),
        await udfFile('b.udf', udfXml({ body: [list(1), list(1), list(3)] }))
    ]);
    const ids = Array.from(result.doc.querySelectorAll('paragraph'), paragraph => paragraph.getAttribute('ListId'));
    assert.deepEqual(ids.slice(0, 3), ['1', '1', '2']);
    assert.equal(ids[3], ids[4]);
    assert.equal(new Set(ids).size, 4, `four lists: ${ids}`);
});

test('a style another file sets differently is kept under a new name, with what uses it', async () => {
    const style = (name, size, family = 'Arial') => `<style name="${name}" family="${family}" size="${size}" />`;
    const result = await merge([
        await udfFile('a.udf', udfXml({ body: ['Bir'], styles: style('hvl-default', 12, 'Times New Roman') + style('ozel', 14) })),
        await udfFile('b.udf', udfXml({ body: ['İki', '<paragraph resolver="ozel">{Özel}</paragraph>'], styles: style('hvl-default', 11, 'Calibri') + style('ozel', 20) }))
    ]);
    const styles = Object.fromEntries(Array.from(result.doc.querySelectorAll('styles > style'), item => [item.getAttribute('name'), item.getAttribute('size')]));
    assert.deepEqual(styles, { 'hvl-default': '12', ozel: '14', 'ozel-2': '20' });
    assert.equal(result.doc.querySelectorAll('paragraph')[2 - 1].nextElementSibling.getAttribute('resolver'), 'ozel-2');
    // The second file's own default font and size, now written on its text
    const second = result.doc.querySelectorAll('paragraph > content')[1];
    assert.deepEqual([second.getAttribute('family'), second.getAttribute('size')], ['Calibri', '11']);
    assert.equal(result.doc.querySelector('paragraph > content').getAttribute('family'), null);
});

test('a file\'s own default font isn\'t written over what its paragraph\'s style sets', async () => {
    const result = await merge([
        await udfFile('a.udf', udfXml({ body: ['Bir'], styles: '<style name="hvl-default" family="Arial" size="12" /><style name="ozel" size="14" />' })),
        await udfFile('b.udf', udfXml({
            body: ['<paragraph resolver="ozel">{Stil}</paragraph>', '<paragraph resolver="koyu">{Koyu}</paragraph>', '<paragraph size="16">{Paragraf}</paragraph>', 'Düz'],
            // "ozel" comes first, so it has its new name by the time the default is looked at
            styles: '<style name="ozel" size="20" /><style name="koyu" bold="true" /><style name="hvl-default" family="Arial" size="11" />'
        }))
    ]);
    const sizes = Array.from(result.doc.querySelectorAll('paragraph > content'), run => run.getAttribute('size'));
    // "koyu" sets no size, so its text took the default's
    assert.deepEqual(sizes, [null, null, '11', null, '11']);
});

test('a file whose default style has another name keeps its look', async () => {
    const file = (name, root, size, body, more = '') => udfFile(name, udfXml({ body, styles: `<style name="${root}" family="Arial" size="${size}" ${more}/>` })
        .replace('resolver="hvl-default"', `resolver="${root}"`));
    const result = await merge([
        await file('a.udf', 'kok-a', 12, ['Bir'], 'bold="true" '),
        await file('b.udf', 'kok-b', 20, ['İki']),
        // The first file's name for its default, used here by a paragraph too
        await file('c.udf', 'kok-a', 9, ['Üç', '<paragraph resolver="kok-a">{Dört}</paragraph>'])
    ]);
    const all = Array.from(result.doc.querySelectorAll('paragraph > content'));
    assert.deepEqual(all.map(run => run.getAttribute('size')), [null, '20', '9', null]);
    assert.deepEqual(all.map(run => run.getAttribute('bold')).slice(0, 3), [null, 'false', 'false']);
    const named = all[3].parentElement.getAttribute('resolver');
    assert.equal(result.doc.querySelector(`styles > style[name="${named}"]`).getAttribute('size'), '9');
});

test('every kind of text formatting a default style sets is kept', async () => {
    const file = (name, attributes) => udfFile(name, udfXml({ body: [name], styles: `<style name="hvl-default" size="12" ${attributes}/>` }));
    const { doc } = await merge([await file('a.udf', 'strikethrough="true" '), await file('b.udf', 'underline="true" superscript="true" background="-256" ')]);
    const second = doc.querySelectorAll('paragraph > content')[1];
    assert.deepEqual(['underline', 'superscript', 'background', 'strikethrough'].map(name => second.getAttribute(name)), ['true', 'true', '-256', 'false']);
});

test('text without a color of its own doesn\'t take the first file\'s', async () => {
    const first = await udfFile('a.udf', udfXml({ body: ['a'], styles: '<style name="hvl-default" size="12" bold="true" foreground="-65536" background="-256" />' }));
    const look = element => ['foreground', 'background', 'bold'].map(name => element.getAttribute(name));
    for (const styles of ['<style name="hvl-default" size="12" />', '']) {
        const { doc } = await merge([first, await udfFile('b.udf', udfXml({ body: ['b'], styles }))]);
        const [own, second] = doc.querySelectorAll('paragraph > content');
        assert.deepEqual(look(own), [null, null, null]);
        assert.deepEqual(look(second), ['-16777216', '-1', 'false'], styles);
    }
});

test('a style called "default" that a paragraph names is kept under a new name too', async () => {
    const styles = size => `<style name="default" size="${size}" /><style name="hvl-default" size="12" />`;
    const body = ['<paragraph resolver="default">{Bir}</paragraph>'];
    const { doc } = await merge([await udfFile('a.udf', udfXml({ body, styles: styles(12) })), await udfFile('b.udf', udfXml({ body, styles: styles(20) }))]);
    const sizes = Array.from(doc.querySelectorAll('paragraph'), paragraph =>
        doc.querySelector(`styles > style[name="${paragraph.getAttribute('resolver')}"]`).getAttribute('size'));
    assert.deepEqual(sizes, ['12', '20']);
});

test('the newest format version among the files is written', async () => {
    const file = (name, format) => udfFile(name, udfXml({ body: [name], format }));
    assert.equal((await merge([await file('a.udf', '1.7'), await file('b.udf', '1.8')])).doc.documentElement.getAttribute('format_id'), '1.8');
    assert.equal((await merge([await file('a.udf', '1.10'), await file('b.udf', '1.8')])).doc.documentElement.getAttribute('format_id'), '1.8');
});

test('signatures, other parts, backgrounds and characters outside the BMP are reported by file', async () => {
    const plain = udfXml({ body: ['Bir'] });
    const background = '<pageFormat mediaSizeName="1" leftMargin="70.9" rightMargin="70.9" topMargin="70.9" bottomMargin="70.9" paperOrientation="1" /><bgImage bgImageData="iVBO" />';
    const { findings, content } = await merge([
        await udfFile('imzali.udf', plain, { 'sign.sgn': 'imza' }),
        await udfFile('arka-plan.udf', udfXml({ body: ['İki'], properties: background })),
        await udfFile('veri.udf', udfXml({ body: ['Üç'], extra: '<data><item>1</item></data>' })),
        await udfFile('emoji.udf', udfXml({ body: ['Dört 😀 beş'] }))
    ]);
    assert.deepEqual(findings, [
        { code: 'mergeSignatures', files: ['imzali.udf'] },
        { code: 'mergeOffsets', files: ['emoji.udf'] },
        { code: 'mergeParts', files: ['veri.udf'] },
        { code: 'mergeBackground', files: ['arka-plan.udf'] }
    ]);
    assert.match(content, /Dört 😀 beş/);
});

test('the first file\'s background is kept, and a file with the same picture elsewhere on the page is reported', async () => {
    const page = (left, format = '1.0') => udfXml({ body: ['Bir'], properties: '<pageFormat mediaSizeName="1" leftMargin="70.9" rightMargin="70.9" ' +
        `topMargin="70.9" bottomMargin="70.9" paperOrientation="1" /><bgImage bgImageData="iVBO" bgImageLeftMargin="${left}" bgImageUpMargin="42${format.slice(1)}" />` });
    const { findings, doc } = await merge([await udfFile('a.udf', page('0.0')), await udfFile('ayni.udf', page('0', '1')), await udfFile('sagda.udf', page('200.0'))]);
    assert.equal(doc.querySelectorAll('bgImage').length, 1);
    assert.equal(doc.querySelector('bgImage').getAttribute('bgImageLeftMargin'), '0.0');
    assert.deepEqual(findings, [{ code: 'mergeBackground', files: ['sagda.udf'] }]);
});

test('a .udf saved as bare XML is read too', async () => {
    const bare = Object.assign(Buffer.from(`\uFEFF${udfXml({ body: ['Düz XML'] })}`, 'utf8'), { name: 'b.udf' });
    assert.deepEqual(runs(await merge([await udfFile('a.udf', udfXml({ body: ['Bir'] })), bare])), ['Bir', 'Düz XML']);
});

test('a file that can\'t be merged stops the merge, and is named', async () => {
    const good = await udfFile('a.udf', udfXml({ body: ['Bir'] }));
    const cases = [
        ['word.udf', Object.assign(await buildDocx('<w:p/>'), { name: 'word.udf' }), 'notUdf'],
        ['metin.udf', Object.assign(Buffer.from('düz metin'), { name: 'metin.udf' }), 'notUdf'],
        ['pdf.udf', Object.assign(Buffer.from('%PDF-1.7\n%\xE2\xE3\xCF\xD3', 'latin1'), { name: 'pdf.udf' }), 'notUdf'],
        ['baska.udf', await udfFile('baska.udf', '<other/>'), 'notUdf'],
        ['kesik.udf', await udfFile('kesik.udf', udfXml({ body: ['Bir'] }).slice(0, 200)), 'damaged'],
        ['zip.udf', Object.assign(good.subarray(0, 60), { name: 'zip.udf' }), 'damaged'],
        ['dev.udf', Object.assign(declareSize(good, 'content.xml', 200 * 1024 * 1024), { name: 'dev.udf' }), 'tooLarge']
    ];
    for (const [name, file, code] of cases) {
        await assert.rejects(merge([good, file]), error => {
            assert.equal(error.code, code, name);
            assert.equal(error.file, name);
            return true;
        });
    }
});

test('this converter\'s own output merges, with headers, footers, notes and tables', async () => {
    const p = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const options = name => ({
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>',
        parts: [
            { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(`Üst ${name}`) },
            { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(`Alt ${name}`) }
        ]
    });
    const table = '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Hücre 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Hücre 2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const sources = await Promise.all(['A', 'B'].map(name => convertBody(p(`Gövde ${name}`) + table + p(escape('Son')), options(name))));
    const files = await Promise.all(sources.map(({ xml }, i) => udfFile(`${i}.udf`, xml)));
    const result = await merge(files);
    const words = source => runs(source, 'elements content').map(text => text.trim()).filter(Boolean);
    const expected = [...words(sources[0]).filter(text => text !== 'Alt A'),
        ...words(sources[1]).filter(text => !/^(?:Üst|Alt) B$/.test(text)), 'Alt A'];
    assert.deepEqual(words(result), expected);
    assert.equal(result.doc.querySelectorAll('table').length, 2);
});

test('a content.xml that isn\'t UTF-8 is read in the encoding it declares, or refused', async () => {
    const turkish = { ğ: 0xF0, ı: 0xFD, ş: 0xFE, Ğ: 0xD0, İ: 0xDD, Ş: 0xDE };
    const inEncoding = (xml, encoding) => Buffer.from([...xml.replace('UTF-8', encoding)].map(char => turkish[char] || char.charCodeAt(0)));
    const xml = udfXml({ body: ['Üçüncü kişiye ığdır İŞ'] });
    const first = await udfFile('a.udf', udfXml({ body: ['Bir'] }));
    for (const encoding of ['windows-1254', 'ISO-8859-9']) {
        const bare = Object.assign(inEncoding(xml, encoding), { name: 'b.udf' });
        for (const file of [await udfFile('b.udf', inEncoding(xml, encoding)), bare]) {
            assert.deepEqual(runs(await merge([first, file])), ['Bir', 'Üçüncü kişiye ığdır İŞ'], encoding);
        }
    }
    // UTF-8 text is UTF-8, whatever the declaration says
    const misnamed = await udfFile('b.udf', xml.replace('UTF-8', 'windows-1254'));
    assert.deepEqual(runs(await merge([first, misnamed])), ['Bir', 'Üçüncü kişiye ığdır İŞ']);
    // Bytes that stand for no character would be lost letters
    await assert.rejects(merge([first, await udfFile('c.udf', inEncoding(xml, 'UTF-8'))]), { code: 'damaged', file: 'c.udf' });
});

/** A UDF written by udfXml, with its offsets counting characters instead of UTF-16 units */
function countingCharacters(xml) {
    const pool = /<!\[CDATA\[([\s\S]*?)\]\]>/.exec(xml)[1];
    const count = units => Array.from(pool.slice(0, units)).length;
    return xml.replace(/startOffset="(\d+)" length="(\d+)"/g, (match, start, length) =>
        `startOffset="${count(+start)}" length="${count(+start + +length) - count(+start)}"`);
}

test('files whose offsets count an emoji as one character keep their text, beside files that count two', async () => {
    const tab = '<paragraph>{Not 📎}<tab startOffset="0" length="0" />{ ek}</paragraph>';
    const sources = [
        udfXml({ header: ['Üst 😀'], body: ['Birinci 😀 belge', 'sonu'], footer: ['Alt 😀 A'] }),
        udfXml({ header: ['Üst 😀😀 B'], body: ['Talep', tab, 'arz'], footer: ['Alt B'] }),
        // No line breaks between the paragraphs, as this converter writes them
        udfXml({ body: ['<paragraph>{Yalnız 😀}</paragraph>', '<paragraph>{bitişik}</paragraph>'] })
    ];
    const expected = ['Üst 😀', 'Birinci 😀 belge', 'sonu', 'Talep', 'Not 📎', ' ek', 'arz', 'Yalnız 😀', 'bitişik', 'Alt 😀 A'];
    for (const counting of [[], [0], [1], [2], [0, 1, 2]]) {
        const files = await Promise.all(sources.map((xml, i) => udfFile(`${i}.udf`, counting.includes(i) ? countingCharacters(xml) : xml)));
        const result = await merge(files);
        assert.deepEqual(runs(result), expected, `counting characters: ${counting}`);
        assert.deepEqual(result.findings.find(({ code }) => code === 'mergeOffsets').files, ['0.udf', '1.udf', '2.udf']);
    }
});

test('offsets counting characters are recognized whichever way a file writes the ends of its paragraphs', async () => {
    const file = (lines, { separator = '', end = '' } = {}) => {
        let count = 0;
        const paragraphs = lines.map(line => {
            const length = Array.from(line).length;
            const xml = `<paragraph><content startOffset="${count}" length="${length}" /></paragraph>`;
            count += length + separator.length;
            return xml;
        }).join('');
        return `<template format_id="1.8"><content><![CDATA[${lines.join(separator)}${end}]]></content><properties /><elements>${paragraphs}</elements><styles /></template>`;
    };
    for (const [name, lines, ends] of [
        ['a last paragraph that is empty', ['Not 😀 ek', 'Talep', '\u200B'], {}],
        ['the same with a line break at the end', ['Not 😀 ek', 'Talep', '\u200B'], { end: '\n' }],
        ['a last cell with a blank', ['Not 😀 ek', 'Talep', ' '], {}],
        ['line breaks in the elements', ['Not 😀 ek\n', 'Talep\n', 'Sonuç\n'], {}],
        ['line breaks between them', ['Not 😀 ek', 'Talep', '\u200B'], { separator: '\n', end: '\n' }]
    ]) {
        const result = await merge([await udfFile('a.udf', file(lines, ends)), await udfFile('b.udf', udfXml({ body: ['Son'] }))]);
        assert.deepEqual(runs(result), [...lines, 'Son'], name);
    }
});

test('an empty last paragraph past the end of the pool keeps its line break', async () => {
    const xml = udfXml({ body: ['Bir', '<paragraph>{?}</paragraph>'] }).replace('?]]>', ']]>');
    const result = await merge([await udfFile('a.udf', xml), await udfFile('b.udf', udfXml({ body: ['Son'] }))]);
    assert.deepEqual(runs(result), ['Bir', '\n', 'Son']);
});

test('the first file\'s pool isn\'t added to when a body element points into its header', async () => {
    const pointing = '<page-break><paragraph><content startOffset="0" length="1" /></paragraph></page-break>';
    const first = udfXml({ header: ['Büro A'], body: ['Bir', pointing, 'İki'], footer: ['Alt'] });
    const result = await merge([await udfFile('a.udf', first), await udfFile('b.udf', udfXml({ body: ['Son'] }))]);
    assert.equal(result.content, 'Büro A\nBir\nİki\nSon\nAlt\n');
    assert.deepEqual(runs(result), ['Büro A', 'Bir', 'B', 'İki', 'Son', 'Alt']);
});

test('the first file\'s header and footer keep their text wherever the pool has it', async () => {
    const pool = 'Gövde bir\nAlt\nÜST BİLGİ\n';
    const at = text => `<content startOffset="${pool.indexOf(text)}" length="${text.length}" />`;
    const first = udfXml({}).replace('<![CDATA[]]>', `<![CDATA[${pool}]]>`).replace(/<elements([^>]*)>/,
        `<elements$1><header><paragraph>${at('ÜST BİLGİ')}</paragraph></header><paragraph>${at('Gövde bir')}</paragraph><footer><paragraph>${at('Alt')}</paragraph></footer>`);
    const result = await merge([await udfFile('a.udf', first), await udfFile('b.udf', udfXml({ body: ['İkinci'] }))]);
    assert.deepEqual(runs(result), ['ÜST BİLGİ', 'Gövde bir', 'İkinci', 'Alt']);
    assert.equal(result.content, 'ÜST BİLGİ\nGövde bir\nİkinci\nAlt\n');
});

test('a further header or footer is no part of the body', async () => {
    const two = udfXml({ body: ['<header>{Üst 1}</header>', '<header>{Üst 2}</header>', 'Gövde', '<footer>{Alt 1}</footer>', '<footer>{Alt 2}</footer>'] });
    const plain = udfXml({ body: ['Düz'] });
    const second = await merge([await udfFile('a.udf', plain), await udfFile('b.udf', two)]);
    assert.deepEqual(children(second.doc), ['paragraph', 'page-break', 'paragraph']);
    assert.doesNotMatch(second.content, /Üst|Alt/);
    assert.deepEqual(second.findings, [{ code: 'mergeHeaders', files: ['b.udf'] }]);
    const first = await merge([await udfFile('b.udf', two), await udfFile('a.udf', plain)]);
    assert.deepEqual(children(first.doc), ['header', 'header', 'paragraph', 'page-break', 'paragraph', 'footer', 'footer']);
    assert.deepEqual(runs(first, 'elements content'), ['Üst 1', 'Üst 2', 'Gövde', 'Düz', 'Alt 1', 'Alt 2']);
});

test('a dropped header leaves no text behind, though a body element points into it', async () => {
    // The format's own page break example points at the start of the pool
    const pointing = '<page-break><paragraph><content startOffset="0" length="1" /></paragraph></page-break>';
    const file = await udfFile('b.udf', udfXml({ header: ['Büro B', 'Adres'], body: ['Gövde', pointing, 'son'] }));
    const result = await merge([await udfFile('a.udf', udfXml({ body: ['A'] })), file]);
    assert.equal(result.content, 'A\nB\nGövde\nson\n');
    assert.deepEqual(runs(result), ['A', 'Gövde', 'B', 'son']);
});

test('body text no element points at is kept, and a run past the end takes in no other file\'s text', async () => {
    const loose = udfXml({ header: ['Üst'], body: ['Bir', 'İki'], footer: ['Alt'] }).replace('Bir\n', 'Bir\nSAHİPSİZ\n')
        .replace(/startOffset="(\d+)"/g, (match, start) => `startOffset="${+start > 4 ? +start + 9 : start}"`);
    const result = await merge([await udfFile('a.udf', loose), await udfFile('b.udf', loose),
        await udfFile('c.udf', udfXml({ body: ['Taşan'] }).replace('length="5"', 'length="50"')), await udfFile('d.udf', udfXml({ body: ['Son'] }))]);
    assert.equal(result.content, 'Üst\nBir\nSAHİPSİZ\nİki\nBir\nSAHİPSİZ\nİki\nTaşan\nSon\nAlt\n');
    assert.deepEqual(runs(result), ['Üst', 'Bir', 'İki', 'Bir', 'İki', 'Taşan\n', 'Son', 'Alt']);
    assert.deepEqual(result.findings.find(({ code }) => code === 'mergeUnshownText'), { code: 'mergeUnshownText', files: ['a.udf', 'b.udf'] });
});

test('text no element shows is reported; blanks, picture and tab characters, and headers left out are not', async () => {
    const plain = await udfFile('a.udf', udfXml({ body: ['Bir'] }));
    const reported = async xml => (await merge([plain, await udfFile('b.udf', xml)])).findings.filter(({ code }) => code === 'mergeUnshownText');
    const atEnd = text => udfXml({ body: ['Gövde'] }).replace('Gövde\n', `Gövde\n${text}`);
    assert.deepEqual(await reported(atEnd('sahipsiz')), [{ code: 'mergeUnshownText', files: ['b.udf'] }]);
    for (const blank of ['', '\n\n \t', '\u200B\n', '\uFFFC\n']) assert.deepEqual(await reported(atEnd(blank)), [], JSON.stringify(blank));
    assert.deepEqual(await reported(udfXml({ header: ['Üst'], body: ['Gövde'], footer: ['Alt'] })), []);
    // Offsets that count an emoji as one character still show everything
    const pool = '😀😀 metin\nson\n';
    const counted = udfXml({}).replace('<![CDATA[]]>', `<![CDATA[${pool}]]>`).replace(/<elements([^>]*)>/,
        '<elements$1><paragraph><content startOffset="0" length="8" /></paragraph><paragraph><content startOffset="9" length="3" /></paragraph>');
    assert.deepEqual(await reported(counted), []);
});

test('a file with very many text elements merges', async () => {
    const count = 130000;
    const paragraphs = Array.from({ length: count }, (item, i) => `<paragraph><content startOffset="${i * 2}" length="1"/></paragraph>`).join('');
    const xml = `<template format_id="1.8"><content><![CDATA[${'x\n'.repeat(count)}]]></content><properties/><elements>${paragraphs}</elements><styles/></template>`;
    const { UdfMerger } = loadConverter();
    const merged = await new UdfMerger().merge([await udfFile('a.udf', udfXml({ body: ['Bir'] })), await udfFile('b.udf', xml)]);
    assert.equal(merged.xml.match(/<content startOffset/g).length, count + 1);
    assert.match(merged.xml, new RegExp(`startOffset="${count * 2 + 2}"`));
});

test('text whose file gives it no font or size doesn\'t take the first file\'s, and is reported', async () => {
    const first = await udfFile('a.udf', udfXml({ body: ['a'], styles: '<style name="hvl-default" family="Arial" size="16" />' }));
    const plain = '<style name="default" family="Dialog" size="12" />';
    const cases = [
        // The style called "default", where there is one, and else what the format documents
        [udfXml({ body: ['b'], styles: plain }).replace(' resolver="hvl-default"', ''), 'Dialog', '12'],
        [udfXml({ body: ['b'], styles: `${plain}<style name="hvl-default" family="Calibri" />` }), 'Calibri', '12'],
        [udfXml({ body: ['b'], styles: '<style name="hvl-default" size="14" />' }), 'Times New Roman', '14'],
        [udfXml({ body: ['b'] }), 'Times New Roman', '11']
    ];
    for (const [xml, family, size] of cases) {
        const { doc, findings } = await merge([first, await udfFile('b.udf', xml)]);
        const run = doc.querySelectorAll('paragraph > content')[1];
        assert.deepEqual([run.getAttribute('family'), run.getAttribute('size')], [family, size]);
        assert.deepEqual(findings, [{ code: 'mergeDefaultFont', files: ['b.udf'] }]);
    }
    // Also when the merge gives the style called "default" another name, because text names it
    const renamed = udfXml({ body: ['<paragraph resolver="default">{x}</paragraph>', 'b'], styles: plain }).replace(' resolver="hvl-default"', '');
    const other = await udfFile('a.udf', udfXml({ body: ['a'], styles: '<style name="default" family="Verdana" size="9" /><style name="hvl-default" family="Arial" size="16" />' }));
    const last = Array.from((await merge([other, await udfFile('b.udf', renamed)])).doc.querySelectorAll('paragraph > content')).pop();
    assert.deepEqual([last.getAttribute('family'), last.getAttribute('size')], ['Dialog', '12']);
    // Nothing is assumed where the text says it itself, or where neither file says it
    const own = await udfFile('b.udf', udfXml({ body: ['b'], attributes: { run: ' family="Calibri" size="10"' } }));
    assert.deepEqual((await merge([first, own])).findings, []);
    const bare = await udfFile('c.udf', udfXml({ body: ['c'] }));
    const { doc, findings } = await merge([bare, bare]);
    assert.equal(doc.querySelector('paragraph > content[size], paragraph > content[family]'), null);
    assert.deepEqual(findings, []);
});

test('a header or footer that differs only in its page number or its look is reported', async () => {
    const styles = '<style name="hvl-default" family="Arial" size="12" />';
    const numbered = (attributes = 'pageNumber-spec="BSP32_40"') => udfXml({ body: ['b', `<footer ${attributes}><paragraph /></footer>`], styles });
    const headed = (paragraph, extra = {}) => udfXml({ body: [`<header>${paragraph}</header>`, 'b'], styles, ...extra });
    const reported = async (a, b) => {
        const { findings } = await merge([await udfFile('a.udf', a), await udfFile('b.udf', b)]);
        return findings.some(({ code }) => code === 'mergeHeaders');
    };
    const plain = udfXml({ body: ['b'], styles });
    const header = headed('<paragraph Alignment="0">{BÜRO A}</paragraph>');
    for (const [name, a, b] of [
        ['page number only in the second', plain, numbered()],
        ['page number only in the first', numbered(), plain],
        ['another page number', numbered(), numbered('pageNumber-spec="BSP32_41"')],
        ['another alignment', header, headed('<paragraph Alignment="2">{BÜRO A}</paragraph>')],
        ['another default size', header, headed('<paragraph>{BÜRO A}</paragraph>', { styles: styles.replace('12', '20') })],
        ['another paragraph', header, headed('<paragraph>{BÜRO}</paragraph><paragraph>{A}</paragraph>')],
        ['a tab for a space', header, headed('<paragraph>{BÜRO\tA}</paragraph>')]
    ]) assert.ok(await reported(a, b), name);
    for (const [name, a, b] of [
        ['the same page number', numbered(), numbered('pageNumber-fontBold="false" pageNumber-spec="BSP32_40"')],
        ['an empty footer', plain, udfXml({ body: ['b', '<footer><paragraph>{\u200B}</paragraph></footer>'], styles })],
        ['another cut and spelling', header, headed('<paragraph LeftIndent="0.0" ListId="7">{BÜRO }{A}</paragraph>')
            .replace('length="1"', 'length="1" size="12.0" bold="false" family="Arial" foreground="-16777216"')],
        ['the look from a named style', headed('<paragraph Alignment="1" size="20">{BÜRO A}</paragraph>'),
            headed('<paragraph resolver="ust">{BÜRO A}</paragraph>', { styles: `${styles}<style name="ust" size="20" Alignment="1" />` })]
    ]) assert.ok(!await reported(a, b), name);
});

test('a background from a source, data in attributes and a page setup left at its defaults are seen as they are', async () => {
    const page = '<pageFormat leftMargin="70" rightMargin="70" topMargin="70" bottomMargin="70" />';
    const written = '<pageFormat mediaSizeName="1" leftMargin="70" rightMargin="70" topMargin="70" bottomMargin="70" paperOrientation="1" headerFOffset="20.0" footerFOffset="20.0" />';
    const file = (name, properties, extra = '') => udfFile(name, udfXml({ body: ['x'], properties, extra }));
    const { findings } = await merge([
        await file('a.udf', written),
        await file('varsayilan.udf', page),
        await file('yatay.udf', page.replace('/>', 'paperOrientation="0" />')),
        await file('kaynak.udf', `${written}<bgImage bgImageSource="/sablon/antet.png" bgImageData="" />`),
        await file('bos.udf', `${written}<bgImage bgImageSource="" bgImageData="" bgImageLeftMargin="42.0" />`),
        await file('oznitelik.udf', written, '<data dosyaNo="2026/1" />'),
        await file('kimlik.udf', written, '<webID id="WEB-1" /><data />')
    ]);
    assert.deepEqual(findings, [
        { code: 'mergeParts', files: ['oznitelik.udf'] },
        { code: 'mergePageSetup', files: ['yatay.udf'] },
        { code: 'mergeBackground', files: ['kaynak.udf'] }
    ]);
    const margin = size => `${written}<bgImage bgImageData="iVBO" bgImageLeftMargin="${size}" />`;
    const moved = await merge([await file('a.udf', margin('42.0')), await file('b.udf', margin('42')), await file('c.udf', margin('90'))]);
    assert.deepEqual(moved.findings, [{ code: 'mergeBackground', files: ['c.udf'] }]);
    const noFormat = await merge([await file('a.udf', '<pageFormat mediaSizeName="1" />'), await udfFile('b.udf', udfXml({ body: ['x'] }).replace(/<properties>.*<\/properties>/, ''))]);
    assert.deepEqual(noFormat.findings, []);
});

const PORTRAIT = '<pageFormat mediaSizeName="1" leftMargin="70.85" rightMargin="70.85" topMargin="70.85" bottomMargin="70.85" paperOrientation="1" />';
const LANDSCAPE = PORTRAIT.replace('paperOrientation="1"', 'paperOrientation="0"');
const numbers = (element, name) => element.getAttribute(name).split(',').map(value => parseFloat(value));

/** Merge a body after a portrait file, or another; its elements, and which files the notes on the page name */
async function annexed(body, { first = PORTRAIT, properties = LANDSCAPE } = {}) {
    const result = await merge([await udfFile('a.udf', udfXml({ body: ['Dilekçe'], properties: first })), await udfFile('ek.udf', udfXml({ body, properties }))]);
    const all = Array.from(result.doc.querySelector('elements').children);
    return { ...result, body: all.slice(2), codes: result.findings.map(({ code }) => code) };
}

test('a landscape file\'s tables, pictures and tab stops are brought to the width of a portrait first file', async () => {
    const cell = (text, more = '') => `<cell${more}><paragraph LeftIndent="0.0" RightIndent="0.0">${text}</paragraph></cell>`;
    const { body: [table, stop, picture, indented, small, page], codes, content } = await annexed([
        `<table columnCount="3" columnSpans="100,200,400" border="borderCell"><row height="20.0">${cell('{a}')}${cell('<image imageData="x" width="500" height="50" startOffset="0" length="0" />{b}', ' colspan="2"')}</row></table>`,
        '<paragraph LeftIndent="0.0" RightIndent="0.0" TabSet="36.0:0:0,699.0:2:1">{Hazırlayan}<tab startOffset="0" length="0" />{\t}{Onaylayan}</paragraph>',
        '<paragraph LeftIndent="0.0" RightIndent="0.0"><image imageData="x" width="680.0" height="204.0" startOffset="0" length="0" /></paragraph>',
        '<paragraph LeftIndent="500.0" RightIndent="0.0" FirstLineIndent="-20.0">{İmza}</paragraph>',
        '<paragraph LeftIndent="0.0" RightIndent="0.0"><image imageData="x" width="120" height="40" startOffset="0" length="0" /></paragraph>',
        '<page-break><paragraph LeftIndent="0.0" RightIndent="0.0"><image imageData="x" width="680" height="68" startOffset="0" length="0" /></paragraph></page-break>'
    ]);
    const width = 595.3 - 2 * 70.85;
    const own = 841.9 - 2 * 70.85;
    assert.deepEqual(numbers(table, 'columnSpans'), [100, 200, 400].map(span => Math.round(span * width / 700)));
    assert.equal(table.querySelector('row').getAttribute('height'), '20.0');
    const inCell = table.querySelector('image');
    assert.ok(Number(inCell.getAttribute('width')) <= 389 - 10.8 && Number(inCell.getAttribute('width')) > 370, inCell.getAttribute('width'));
    assert.match(stop.getAttribute('TabSet'), /^23\.3:0:0,452\.5:2:1$/, 'just before the edge, with its leader');
    assert.ok(Math.abs(Number(picture.firstElementChild.getAttribute('width')) - width) < 0.2);
    assert.ok(Math.abs(Number(picture.firstElementChild.getAttribute('height')) - width * 0.3) < 0.2, 'its proportions kept');
    assert.ok(Math.abs(Number(indented.getAttribute('LeftIndent')) - 500 * width / own) < 0.1);
    assert.ok(Math.abs(Number(indented.getAttribute('FirstLineIndent')) + 20 * width / own) < 0.15);
    assert.equal(small.firstElementChild.getAttribute('width'), '120');
    assert.ok(Number(page.querySelector('image').getAttribute('width')) <= width);
    assert.deepEqual(codes, ['mergePageSetup', 'mergeFitted']);
    assert.ok(content.includes('Hazırlayan\tOnaylayan'));
});

test('what fits the first file\'s page stays as it is: shares, narrow tables, short indents and stops no tab leads to', async () => {
    const grid = Array.from({ length: 18 }, (_, i) => `${(i + 1) * 36}.0:0:0`).join(',');
    const body = [
        '<table columnCount="3" columnSpans="100,100,100"><row><cell><paragraph>{a}</paragraph></cell></row></table>',
        '<table columnCount="2" columnSpans="100.0,150.5"><row><cell><paragraph LeftIndent="60.0">{b}</paragraph></cell></row></table>',
        `<paragraph LeftIndent="72.0" RightIndent="0.0" FirstLineIndent="-72.0" TabSet="${grid}">{KONU}{\t}{: kira}</paragraph>`
    ];
    const layout = ({ body: elements }) => elements.map(element => element.outerHTML.replace(/startOffset="\d+"/g, ''));
    const wide = await annexed(body);
    const same = await annexed(body, { properties: PORTRAIT });
    assert.deepEqual(layout(wide), layout(same));
    assert.deepEqual(wide.codes, ['mergePageSetup']);
    assert.deepEqual(same.codes, []);
});

test('a page the same as the first file\'s, or of an unknown paper, is not fitted; a higher one has its pictures fitted', async () => {
    const body = ['<table columnCount="1" columnSpans="900"><row><cell><paragraph>{a}</paragraph></cell></row></table>',
        '<paragraph><image imageData="x" width="300" height="600" startOffset="0" length="0" /></paragraph>'];
    const values = ({ body: [table, paragraph] }) => [table.getAttribute('columnSpans'), ...['width', 'height'].map(name => paragraph.firstElementChild.getAttribute(name))];
    assert.deepEqual(values(await annexed(body, { properties: PORTRAIT })), ['900', '300', '600']);
    assert.deepEqual(values(await annexed(body, { properties: LANDSCAPE.replace('mediaSizeName="1"', 'mediaSizeName="8"') })), ['900', '300', '600']);
    const higher = await annexed(body, { first: LANDSCAPE, properties: PORTRAIT });
    const [, width, height] = values(higher).map(Number);
    assert.equal(higher.body[0].getAttribute('columnSpans'), '900');
    assert.ok(height > 430 && height <= 453.6 - 16, 'with room for the line it stands on');
    assert.ok(Math.abs(width - height / 2) < 0.2);
    assert.deepEqual(higher.codes, ['mergePageSetup', 'mergeFitted']);
});

test('a table as wide as the first file\'s text is not reported as changed, and columns without a width don\'t keep a wide one from fitting', async () => {
    const table = spans => `<table columnCount="2" columnSpans="${spans}"><row><cell><paragraph>{a}</paragraph></cell><cell><paragraph>{b}</paragraph></cell></row></table>`;
    for (const spans of ['227,227', '151,151,152', '453.6', '227.3,227.1']) {
        const { body: [element], codes } = await annexed([table(spans)]);
        assert.equal(element.getAttribute('columnSpans'), spans);
        assert.deepEqual(codes, ['mergePageSetup'], spans);
    }
    const inside = await annexed([table('350,350').replace('<paragraph>{b}</paragraph>', table('108,108'))]);
    assert.equal(inside.body[0].querySelector('table').getAttribute('columnSpans'), '108,108');
    for (const [spans, written] of [['350,350,', '227,227,'], ['0,700', '0,454']]) {
        const { body: [element], codes } = await annexed([table(spans)]);
        assert.equal(element.getAttribute('columnSpans'), written);
        assert.deepEqual(codes, ['mergePageSetup', 'mergeFitted']);
    }
});

test('a picture of a thin line stays one that can be seen when it is made narrower', async () => {
    const heightOf = async height => {
        const { body: [paragraph] } = await annexed([`<paragraph><image imageData="x" width="680" height="${height}" startOffset="0" length="0" /></paragraph>`]);
        return Number(paragraph.firstElementChild.getAttribute('height'));
    };
    assert.equal(await heightOf('0.5'), 0.5);
    assert.equal(await heightOf('1'), 1);
    assert.equal(await heightOf('1.2'), 1);
    assert.equal(await heightOf('30'), 20);
});

test('a nested table and what is in it are measured against their cell', async () => {
    const { body: [table] } = await annexed(['<table columnCount="2" columnSpans="350,350"><row><cell><paragraph>{a}</paragraph></cell><cell>' +
        '<table columnCount="2" columnSpans="169,170"><row><cell><paragraph LeftIndent="100.0" RightIndent="0.0">{b}</paragraph></cell></row></table></cell></row></table>']);
    assert.deepEqual(numbers(table, 'columnSpans'), [227, 227]);
    const nested = table.querySelector('table');
    assert.ok(numbers(nested, 'columnSpans').reduce((sum, span) => sum + span) <= 227 - 10.8 + 1);
    assert.ok(numbers(nested.querySelector('paragraph'), 'LeftIndent')[0] < 70);
});

// A JPEG with a segment before its picture data, and the parts of its EXIF data
const segment = (marker, data) => Buffer.concat([Buffer.from([0xFF, marker, (data.length + 2) >> 8, (data.length + 2) & 0xFF]), data]);
const jpeg = (...before) => Buffer.concat([Buffer.from([0xFF, 0xD8]), ...before, segment(0xC0, Buffer.from([8, 0, 20, 0, 40, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0])),
    segment(0xDA, Buffer.alloc(10)), Buffer.from([1, 2, 3, 0xFF, 0xD9])]);
const JFIF = segment(0xE0, Buffer.from('JFIF\0\x01\x01\0\0\x01\0\x01\0\0', 'latin1'));
const exif = (orientation, secret) => segment(0xE1, Buffer.concat([Buffer.from('Exif\0\0', 'latin1'),
    Buffer.from([0x4D, 0x4D, 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0]), Buffer.from(secret, 'latin1')]));

test('pictures lose their metadata, but not the way up a camera was held; others stay letter for letter', async () => {
    const image = data => `<paragraph><image imageData="${data}" startOffset="0" length="0" /></paragraph>`;
    const plain = jpeg(JFIF).toString('base64');
    const spaced = `${plain.slice(0, 20)} ${plain.slice(20)}`;
    const cases = [
        [jpeg(JFIF, exif(1, 'gizli yer'), segment(0xFE, Buffer.from('yorum'))).toString('base64'), plain],
        [jpeg(JFIF, exif(6, 'gizli yer')).toString('base64'), jpeg(JFIF, exif(6, '')).toString('base64')],
        [jpeg(JFIF, exif(6, '')).toString('base64'), jpeg(JFIF, exif(6, '')).toString('base64')],
        [spaced, spaced],
        ['iVBO', 'iVBO'], ['bozuk veri!', 'bozuk veri!'],
        [Buffer.from('GIF89a, yorum').toString('base64'), Buffer.from('GIF89a, yorum').toString('base64')]
    ];
    const background = `${PORTRAIT}<bgImage bgImageData="${cases[0][0]}" />`;
    const body = cases.map(([data]) => image(data));
    const { doc, findings } = await merge([await udfFile('a.udf', udfXml({ header: [image(cases[0][0])], body, properties: background })),
        await udfFile('b.udf', udfXml({ header: [image(plain)], body, properties: `${PORTRAIT}<bgImage bgImageData="${plain}" />` }))]);
    const written = cases.map(([, data]) => data);
    assert.deepEqual(Array.from(doc.querySelectorAll('image'), element => element.getAttribute('imageData')), [plain, ...written, ...written]);
    assert.equal(doc.querySelector('bgImage').getAttribute('bgImageData'), plain);
    assert.deepEqual(findings, [], 'the same header and background, whatever their metadata');
});

test('a PNG keeps its orientation too, in a chunk with a right checksum', async () => {
    const { crc32 } = require('node:zlib');
    const chunk = (type, data) => {
        const body = Buffer.concat([Buffer.from(type, 'latin1'), data]);
        const [length, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
        length.writeUInt32BE(data.length);
        sum.writeUInt32BE(crc32(body));
        return Buffer.concat([length, body, sum]);
    };
    const tiff = Buffer.from([0x4D, 0x4D, 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, 8, 0, 0, 0, 0, 0, 0]);
    const png = (...before) => Buffer.concat([Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]), chunk('IHDR', Buffer.alloc(13, 1)),
        ...before, chunk('IDAT', Buffer.alloc(9)), chunk('IEND', Buffer.alloc(0))]).toString('base64');
    const photo = png(chunk('tEXt', Buffer.from('Author\0gizli')), chunk('eXIf', Buffer.concat([tiff, Buffer.from('gizli')])));
    const file = await udfFile('a.udf', udfXml({ body: [`<paragraph><image imageData="${photo}" startOffset="0" length="0" /></paragraph>`] }));
    const { doc } = await merge([file, await udfFile('b.udf', udfXml({ body: ['b'] }))]);
    assert.equal(doc.querySelector('image').getAttribute('imageData'), png(chunk('eXIf', tiff)));
});

test('files of the same name are told apart by their place, in notes and in a failure', async () => {
    const plain = udfXml({ body: ['a'] });
    const headed = udfXml({ header: ['Büro'], body: ['b'] });
    const names = async (...files) => (await merge(await Promise.all(files.map(([name, xml]) => udfFile(name, xml))))).findings;
    assert.deepEqual(await names(['a.udf', plain], ['ek.udf', headed], ['ek.udf', headed]), [{ code: 'mergeHeaders', files: ['2. ek.udf', '3. ek.udf'] }]);
    assert.deepEqual(await names(['a.udf', plain], ['ek.udf', plain], ['b.udf', headed], ['ek.udf', headed]), [{ code: 'mergeHeaders', files: ['b.udf', '4. ek.udf'] }]);
    await assert.rejects(merge([await udfFile('ek.udf', plain), Object.assign(Buffer.from('x'), { name: 'ek.udf' })]), error => error.file === '2. ek.udf');
});
