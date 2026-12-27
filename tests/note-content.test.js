const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { loadConverter, buildDocx, convertBody, assertOffsetsInBounds, textOf, findingSummaries } = require('./helpers');

// What a footnote or endnote holds besides text: pictures are embedded in the note's paragraph,
// through the notes part's own relationships, and what a note can't keep (charts and shapes, text
// boxes, tables) is reported, located in the note, as it is in the body.

const { DOMParser } = new JSDOM('').window;

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const endnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`;
const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' ');
const endnoteMark = '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteRef/></w:r>' + r(' ');
const SEPARATOR = '────────────────────';

const PIC_GRAPHIC = (rId, srcRect = '') => '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/>${srcRect}</pic:blipFill></pic:pic></a:graphicData></a:graphic>`;
/** A run holding an inline DrawingML picture, 1 in by 0.5 in (72 by 36 points) */
const pictureRun = (rId = 'rIdNotePic', srcRect = '') =>
    `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>${PIC_GRAPHIC(rId, srcRect)}</wp:inline></w:drawing></w:r>`;
/** A run holding a picture anchored with text wrapping, 2 in by 1 in */
const anchoredPictureRun = (rId = 'rIdNotePic') => '<w:r><w:drawing><wp:anchor behindDoc="0" relativeHeight="1">' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="1828800" cy="914400"/><wp:wrapSquare wrapText="bothSides"/>${PIC_GRAPHIC(rId)}</wp:anchor></w:drawing></w:r>`;
/** A run holding a VML picture (w:pict), 120 by 40 points */
const vmlPictureRun = (rId = 'rIdNotePic') => '<w:r><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:120pt;height:40pt">' +
    `<v:imagedata r:id="${rId}"/></v:shape></w:pict></w:r>`;
/** Word's way of writing a picture for older readers: DrawingML, with a VML fallback of the same picture */
const alternatePictureRun = (rId = 'rIdNotePic') => '<w:r><mc:AlternateContent>' +
    `<mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>${PIC_GRAPHIC(rId)}</wp:inline></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><v:shape style="width:72pt;height:36pt"><v:imagedata r:id="${rId}"/></v:shape></w:pict></mc:Fallback>` +
    '</mc:AlternateContent></w:r>';
const chartRun = '<w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const vmlShapeRun = '<w:r><w:pict><v:rect style="width:100pt;height:20pt" fillcolor="red"/></w:pict></w:r>';
/** A run holding a text box whose content is the given blocks */
const textBoxRun = blocks => '<w:r><w:drawing><wp:anchor><wp:extent cx="1828800" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${blocks}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const table = rows => '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(inner => `<w:tc>${inner}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const JPEG = Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 0x01]);
const GIF = Buffer.from('GIF89a\x01\x00\x01\x00', 'latin1');
const NOTE_PICTURE = { files: { 'word/media/note.png': PNG }, footnoteRels: { rIdNotePic: 'media/note.png' } };

/**
 * The paragraphs of every notes section, in order, each with its text and its <image> elements.
 * A notes section starts after its separator line.
 */
function notesParagraphs(doc, content) {
    const result = [];
    let inNotes = false;
    for (const paragraph of doc.querySelectorAll('elements > paragraph')) {
        const text = [...paragraph.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('');
        if (text === SEPARATOR || text === '\n') {
            inNotes = text === SEPARATOR;
            continue;
        }
        if (!inNotes) continue;
        result.push({
            text,
            images: [...paragraph.querySelectorAll('image')].map(image => ({
                data: image.getAttribute('imageData'),
                width: image.getAttribute('width'),
                height: image.getAttribute('height'),
                text: textOf(image, content)
            }))
        });
    }
    return result;
}

const occurrencesOf = (parsed, code) => {
    const finding = JSON.parse(JSON.stringify(parsed.findings)).find(entry => entry.code === code);
    return finding ? finding.occurrences : [];
};
const inFootnote = { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } };
const inEndnote = { kind: 'paragraph', paragraph: 1, note: { kind: 'endnote' } };

test('a PNG DrawingML picture in a footnote is an <image> in its paragraph, at its extent, through footnotes.xml.rels', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Önce ') + pictureRun() + r(' sonra')) },
        ...NOTE_PICTURE
    });
    assert.deepEqual(notesParagraphs(doc, content), [{
        text: '1. Önce ￼ sonra',
        images: [{ data: PNG.toString('base64'), width: '72', height: '36', text: '￼' }]
    }]);
    // The body has no picture of its own, and the note's only finding is the one it always had
    assert.equal(doc.querySelectorAll('image').length, 1);
    assert.deepEqual(findingSummaries(parsed.findings).map(finding => finding.code), ['notesMoved']);
});

test('a JPEG picture in an endnote, related through endnotes.xml.rels, is embedded in the endnote', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Metin') + endnoteRef(1)), {
        endnotes: { 1: p(endnoteMark + r('Ek ') + pictureRun('rIdEndPic')) },
        endnoteRels: { rIdEndPic: 'media/end.jpg' },
        files: { 'word/media/end.jpg': JPEG }
    });
    assert.deepEqual(notesParagraphs(doc, content), [{
        text: 'i. Ek ￼',
        images: [{ data: JPEG.toString('base64'), width: '72', height: '36', text: '￼' }]
    }]);
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings)), []);
});

test('a VML picture (v:imagedata) in a note is embedded at its shape\'s size, and a DrawingML picture with a VML fallback once', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1) + footnoteRef(2)), {
        footnotes: {
            1: p(footnoteMark + r('Eski ') + vmlPictureRun()),
            2: p(footnoteMark + r('Çift ') + alternatePictureRun())
        },
        ...NOTE_PICTURE
    });
    const data = PNG.toString('base64');
    assert.deepEqual(notesParagraphs(doc, content), [
        { text: '1. Eski ￼', images: [{ data, width: '120', height: '40', text: '￼' }] },
        { text: '2. Çift ￼', images: [{ data, width: '72', height: '36', text: '￼' }] }
    ]);
    assert.deepEqual(findingSummaries(parsed.findings).map(finding => finding.code), ['notesMoved']);
});

test('a note whose only content is a picture writes the picture, not the empty-note placeholder', async () => {
    const { doc, content } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + pictureRun()) },
        ...NOTE_PICTURE
    });
    assert.deepEqual(notesParagraphs(doc, content).map(note => note.text), ['1. ￼']);
    assert.equal(content.includes('[Empty footnote]'), false);
});

test('a note picture with no relationship is missingImage, and a GIF one unsupportedImage, located in the note', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1) + endnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Kayıp resim') + pictureRun('rIdNowhere')) },
        endnotes: { 1: p(endnoteMark + r('Hareketli') + pictureRun('rIdGif')) },
        endnoteRels: { rIdGif: 'media/anim.gif' },
        files: { 'word/media/anim.gif': GIF }
    });
    // The missing one writes nothing; the GIF is embedded as it is, as in the body
    assert.deepEqual(notesParagraphs(doc, content).map(note => note.text), ['1. Kayıp resim', 'i. Hareketli￼']);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'missingImage', count: 1, examples: ['Kayıp resim'] },
        { code: 'unsupportedImage', count: 1, examples: ['GIF'] },
        { code: 'notesMoved', count: 1, examples: ['Kayıp resim'] }
    ]);
    assert.deepEqual(occurrencesOf(parsed, 'missingImage'), [{ example: 'Kayıp resim', location: inFootnote }]);
    assert.deepEqual(occurrencesOf(parsed, 'unsupportedImage'), [{ example: 'GIF', location: inEndnote }]);
});

test('a note\'s picture findings are recorded for each reference to the note, as its text findings are', async () => {
    const { doc, parsed } = await convertBody(p(r('Bir') + footnoteRef(1)) + p(r('İki') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Kayıp') + pictureRun('rIdNowhere')) }
    });
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.deepEqual(occurrencesOf(parsed, 'missingImage').map(occurrence => occurrence.location), [
        inFootnote, { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } }
    ]);
});

test('a floating picture in a note is embedded inline and reported as floatingImages, in the note', async () => {
    const { doc, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Yüzen') + anchoredPictureRun()) },
        ...NOTE_PICTURE
    });
    assert.deepEqual([...doc.querySelectorAll('image')].map(image => [image.getAttribute('width'), image.getAttribute('height')]),
        [['144', '72']]);
    assert.deepEqual(occurrencesOf(parsed, 'floatingImages'), [{ example: 'Yüzen', location: inFootnote }]);
});

test('a picture example comes from its own note, not a neighbouring one in the notes part', async () => {
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1) + footnoteRef(2)), {
        footnotes: { 1: p(footnoteMark + r('Birinci not')), 2: p(footnoteMark + pictureRun('rIdNowhere')) }
    });
    // The second note has no text of its own, so no example is taken from the first
    assert.deepEqual(occurrencesOf(parsed, 'missingImage'), [{ example: '', location: inFootnote }]);
});

test('a cropped note picture is cut down by the cropper, and without one reported as croppedImages in the note', async () => {
    const srcRect = '<a:srcRect r="50000"/>';
    const options = { footnotes: { 1: p(footnoteMark + r('Kırpık') + pictureRun('rIdNotePic', srcRect)) }, ...NOTE_PICTURE };
    const convertWith = async cropImage => {
        const { DocxParser, UdfGenerator } = loadConverter();
        const parser = new DocxParser();
        parser.cropImage = cropImage;
        const parsed = await parser.parse(await buildDocx(p(r('Metin') + footnoteRef(1)), options));
        const udf = await JSZip.loadAsync(await (await new UdfGenerator().generate(parsed)).arrayBuffer());
        const doc = new DOMParser().parseFromString(await udf.file('content.xml').async('string'), 'application/xml');
        assertOffsetsInBounds({ doc, content: doc.querySelector('template > content').textContent });
        return { parsed: JSON.parse(JSON.stringify(parsed)), doc };
    };

    const visible = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x50]);
    const calls = [];
    const cut = await convertWith(async (bytes, format, crop) => {
        calls.push({ format, crop: { ...crop } });
        return visible;
    });
    assert.deepEqual(calls, [{ format: 'PNG', crop: { left: 0, top: 0, right: 0.5, bottom: 0 } }]);
    assert.equal(cut.doc.querySelector('image').getAttribute('imageData'), visible.toString('base64'));
    assert.deepEqual(cut.parsed.findings.map(finding => finding.code), ['notesMoved']);

    const whole = await convertWith(null);
    assert.equal(whole.doc.querySelector('image').getAttribute('imageData'), PNG.toString('base64'));
    assert.deepEqual(occurrencesOf(whole.parsed, 'croppedImages'), [{ example: 'Kırpık', location: inFootnote }]);
});

test('a hidden picture in a note is neither written nor decoded', async () => {
    const hiddenPicture = pictureRun().replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const { DocxParser } = loadConverter();
    const parsed = await new DocxParser().parse(await buildDocx(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Gizli resim') + hiddenPicture) },
        ...NOTE_PICTURE
    }));
    assert.deepEqual(Object.keys(parsed.images), []);
    assert.equal(parsed.findings.some(finding => ['missingImage', 'unsupportedImage'].includes(finding.code)), false);
});

test('a chart or shape in a note is unconvertedDrawing, located in the note', async () => {
    const { doc, parsed } = await convertBody(p(r('Metin') + footnoteRef(1) + endnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Grafik') + chartRun) },
        endnotes: { 1: p(endnoteMark + r('Şekil') + vmlShapeRun) }
    });
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.deepEqual(occurrencesOf(parsed, 'unconvertedDrawing'), [
        { example: 'Grafik', location: inFootnote },
        { example: 'Şekil', location: inEndnote }
    ]);
});

test('a text box in a note keeps its text in the note and is reported as textBoxes, located in the note', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(r('Kutu metni')))) }
    });
    assert.ok(notesParagraphs(doc, content).map(note => note.text).join('|').includes('Kutu metni'));
    assert.deepEqual(occurrencesOf(parsed, 'textBoxes'), [{ example: 'Kutu metni', location: inFootnote }]);
    // A text box with nothing in it isn't reported, in a note as in the body
    const empty = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(''))) }
    });
    assert.deepEqual(occurrencesOf(empty.parsed, 'textBoxes'), []);
});

test('a text box in a note showing only a picture is reported, and its picture embedded', async () => {
    const { doc, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(pictureRun()))) },
        ...NOTE_PICTURE
    });
    assert.equal(doc.querySelectorAll('image').length, 1);
    assert.deepEqual(occurrencesOf(parsed, 'textBoxes'), [{ example: '', location: inFootnote }]);
    assert.equal(parsed.findings.some(finding => finding.code === 'missingImage'), false);
});

test('a table in a note is written one paragraph per cell and reported as noteTables, once per table, in the note', async () => {
    const nested = table([[p(r('İç hücre')), p(r('İç iki'))]]);
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1) + endnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Tablolu not')) + table([[p(r('Sol')), p(r('Sağ'))], [p(''), p(r('Alt'))]]) },
        endnotes: { 1: p(endnoteMark + r('Son')) + table([[p(r('Dış')), nested + p('')]]) }
    });
    assert.deepEqual(notesParagraphs(doc, content).map(note => note.text),
        ['1. Tablolu not', 'Sol', 'Sağ', '​', 'Alt', 'i. Son', 'Dış', 'İç hücre', 'İç iki', '​']);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'notesMoved', count: 1, examples: ['Tablolu not Sol Sağ Alt'] },
        { code: 'noteTables', count: 2, examples: ['Sol', 'Dış'] }
    ]);
    assert.deepEqual(occurrencesOf(parsed, 'noteTables').map(occurrence => occurrence.location), [inFootnote, inEndnote]);
});

test('a note with only text gives only notesMoved, and the body\'s own picture findings are unchanged', async () => {
    const { parsed } = await convertBody(p(r('Gövde') + pictureRun('rIdBodyMissing')) + p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Düz not')) }
    });
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings)), [
        { code: 'missingImage', count: 1, examples: ['Gövde'], occurrences: [{ example: 'Gövde', location: { kind: 'paragraph', paragraph: 1 } }] },
        { code: 'notesMoved', count: 1, examples: ['Düz not'],
            occurrences: [{ example: 'Düz not', location: { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } } }] }
    ]);
});

test('a text box Word writes with a VML fallback is read once in a note: its text written once, reported once', async () => {
    const box = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="1828800" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${p(r('Kutu') + pictureRun())}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
        `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${p(r('Kutu') + vmlPictureRun())}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
        '</mc:AlternateContent></w:r>';
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + box) },
        ...NOTE_PICTURE
    });
    assert.equal(content.split('Kutu').length - 1, 1, content);
    assert.equal(doc.querySelectorAll('image').length, 1);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'notesMoved', count: 1, examples: ['Çapa Kutu'] },
        { code: 'textBoxes', count: 1, examples: ['Kutu'] }
    ]);
});

test('a hidden picture in a note\'s text box is not decoded through the run anchoring the text box', async () => {
    const hiddenPicture = pictureRun().replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const { DocxParser } = loadConverter();
    const parsed = await new DocxParser().parse(await buildDocx(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(r('Kutu') + hiddenPicture))) },
        ...NOTE_PICTURE
    }));
    assert.deepEqual(Object.keys(parsed.images), []);
});

test('a text box in a note anchored in deleted content is left out, its picture with it, as Accept All removes it', async () => {
    const deletedBox = `<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z">${textBoxRun(p(r('Silinen') + pictureRun()) + table([[p(r('Hücre')), p('')]]))}</w:del>`;
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + deletedBox) },
        ...NOTE_PICTURE
    });
    assert.deepEqual(notesParagraphs(doc, content).map(note => note.text), ['1. Çapa']);
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.deepEqual(Object.keys(parsed.images), []);
    assert.equal(parsed.findings.some(finding => ['textBoxes', 'noteTables'].includes(finding.code)), false);
});

test('a text box anchored in a hidden run of a note is left out and reported as hidden text, as in the body', async () => {
    const hiddenAnchor = textBoxRun(p(r('Kutu') + pictureRun())).replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const { doc, content, parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + hiddenAnchor) },
        ...NOTE_PICTURE
    });
    assert.deepEqual(notesParagraphs(doc, content).map(note => note.text), ['1. Çapa']);
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.deepEqual(occurrencesOf(parsed, 'textBoxes'), []);
    assert.deepEqual(occurrencesOf(parsed, 'hiddenText'), [{ example: 'Kutu', location: inFootnote }]);
});

test('a note text box whose only picture is hidden, deleted or missing shows nothing, and isn\'t reported', async () => {
    const hidden = pictureRun().replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const deleted = `<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z">${pictureRun()}</w:del>`;
    for (const [name, inner] of [['hidden', hidden], ['deleted', deleted], ['missing', pictureRun('rIdNowhere')]]) {
        const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
            footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(inner))) },
            ...NOTE_PICTURE
        });
        assert.deepEqual(occurrencesOf(parsed, 'textBoxes'), [], name);
    }
});

test('a note\'s text box text is read once: its hidden text reported once, the notesMoved example in reading order', async () => {
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Çapa') + textBoxRun(p(r('Kutu') + r('gizli', '<w:vanish/>')))) }
    });
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'hiddenText', count: 1, examples: ['gizli'] },
        { code: 'notesMoved', count: 1, examples: ['Çapa Kutu'] },
        { code: 'textBoxes', count: 1, examples: ['Kutu'] }
    ]);
});

test('a turned note picture without a cropper, and a cropped or turned VML one, are reported in the note', async () => {
    const turned = pictureRun().replace('<pic:pic>', '<pic:pic><pic:spPr><a:xfrm rot="5400000"/></pic:spPr>');
    const vmlCropped = vmlPictureRun().replace('<v:imagedata ', '<v:imagedata croptop="10000f" ');
    const vmlTurned = vmlPictureRun().replace('style="', 'style="rotation:90;');
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Döndürülmüş') + turned) + p(r('VML kırpık') + vmlCropped) + p(r('VML dönük') + vmlTurned) },
        ...NOTE_PICTURE
    });
    assert.deepEqual(occurrencesOf(parsed, 'croppedImages'), [{ example: 'VML kırpık', location: inFootnote }]);
    assert.deepEqual(occurrencesOf(parsed, 'rotatedImages'), [
        { example: 'Döndürülmüş', location: inFootnote },
        { example: 'VML dönük', location: inFootnote }
    ]);
});

test('a note table all of whose rows are deleted is gone, and isn\'t reported as noteTables', async () => {
    const deletedRow = '<w:tr><w:trPr><w:del w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>' +
        `<w:tc>${p(r('Silinen satır'))}</w:tc></w:tr>`;
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(footnoteMark + r('Not')) + `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${deletedRow}</w:tbl>` }
    });
    assert.equal(parsed.findings.some(finding => finding.code === 'noteTables'), false);
});
