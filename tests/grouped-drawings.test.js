const { test } = require('node:test');
const assert = require('node:assert/strict');
const { loadConverter, buildDocx, convertBody, findingSummaries } = require('./helpers');
const { JSDOM } = require('jsdom');
const JSZip = require('jszip');

// Pictures Word groups (Insert › Shapes, then Group) or puts on a drawing canvas are written one
// after another, each at its own size scaled through the groups holding it, and the group is
// reported (groupedDrawings) when it holds more than one picture or a line or shape that is left
// out. A lone picture keeps its wp:extent size.

const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const WPC = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';
const PICTURE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const p = inner => `<w:p>${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;

const emu = points => Math.round(points * 12700);
const size = (name, width, height) => `<${name === 'extent' ? 'wp' : 'a'}:${name} cx="${emu(width)}" cy="${emu(height)}"/>`;

/** A picture of a group or canvas, sized in its group's child coordinates (none: no a:xfrm) */
const pic = (rId, width, height, blipFill = '', xfrmAttributes = '') => '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Resim"/><pic:cNvPicPr/></pic:nvPicPr>' +
    `<pic:blipFill><a:blip r:embed="${rId}"/>${blipFill}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr>${width ? `<a:xfrm${xfrmAttributes}><a:off x="0" y="0"/>${size('ext', width, height)}</a:xfrm>` : ''}<a:prstGeom prst="rect"/></pic:spPr></pic:pic>`;
/** A line (a shape with no picture and no text box) */
const line = '<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="0"/></a:xfrm>' +
    '<a:prstGeom prst="line"/></wps:spPr><wps:bodyPr/></wps:wsp>';
/** A text box showing the given paragraphs */
const textBoxShape = paragraphs => `<wps:wsp><wps:spPr/><wps:txbx><w:txbxContent>${paragraphs}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;
/** A group's properties: its box (ext) in its parent's coordinates, and the child coordinates (chExt) spanning it */
const groupProperties = (width, height, childWidth = width, childHeight = height) =>
    `<wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>${size('ext', width, height)}<a:chOff x="0" y="0"/>` +
    `${size('chExt', childWidth, childHeight)}</a:xfrm></wpg:grpSpPr>`;
/** A group (wpg:wgp), the graphic of a w:drawing */
const group = (inner, ...box) => `<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/>${groupProperties(...box)}${inner}</wpg:wgp>`;
/** A group nested in another group (wpg:grpSp) */
const nestedGroup = (inner, ...box) => `<wpg:grpSp><wpg:cNvGrpSpPr/>${groupProperties(...box)}${inner}</wpg:grpSp>`;
/** A drawing canvas (wpc:wpc), whose children are sized in EMUs */
const canvas = inner => `<wpc:wpc xmlns:wpc="${WPC}"><wpc:bg/><wpc:whole/>${inner}</wpc:wpc>`;
/** A run holding a w:drawing of the graphic, inline or anchored, whose wp:extent is width by height points */
const drawingRun = (graphic, width, height, { anchor = false, uri = WPG } = {}) => {
    const holder = anchor ? 'anchor' : 'inline';
    const position = anchor ? '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>' : '';
    return `<w:r><w:drawing><wp:${holder}>${position}${size('extent', width, height)}${anchor ? '<wp:wrapNone/>' : ''}` +
        `<a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:${holder}></w:drawing></w:r>`;
};
const canvasRun = (inner, width, height) => drawingRun(canvas(inner), width, height, { uri: WPC });
/** A lone picture, inline, at wp:extent width by height points */
const lonePicture = (rId, width, height) => drawingRun(pic(rId, 10, 10), width, height, { uri: PICTURE_URI });

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const PNG2 = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x02]);
const MEDIA = { media: { 'image1.png': PNG, 'image2.png': PNG2 } };
const ONE = PNG.toString('base64');
const TWO = PNG2.toString('base64');

const images = (doc, selector = 'elements image') => [...doc.querySelectorAll(selector)].map(image => ({
    data: image.getAttribute('imageData'),
    width: Number(image.getAttribute('width')),
    height: Number(image.getAttribute('height'))
}));
const plain = value => JSON.parse(JSON.stringify(value));
const occurrences = (parsed, code) => {
    const finding = plain(parsed.findings).find(entry => entry.code === code);
    return finding ? finding.occurrences : [];
};
const codes = parsed => plain(parsed.findings).map(finding => finding.code);
const atParagraph = (example, paragraph = 1) => ({ example, location: { kind: 'paragraph', paragraph } });

test('a group of a picture and a line writes the picture at its own size, not the group\'s, and reports the group', async () => {
    const { doc, parsed } = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72) + line, 216, 72), 216, 72) + r('Hukuk Bürosu')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(codes(parsed), ['groupedDrawings']);
    assert.deepEqual(occurrences(parsed, 'groupedDrawings'), [atParagraph('Hukuk Bürosu')]);
});

test('a group of two pictures writes both, in order, each scaled through the group\'s child extents', async () => {
    // The group's child coordinates are twice its box: each picture is shown at half its a:ext
    const inner = pic('rId_image1', 144, 144) + pic('rId_image2', 288, 144);
    const { doc, parsed } = await convertBody(p(drawingRun(group(inner, 216, 72, 432, 144), 216, 72) + r('İmza')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 144, height: 72 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['İmza'] }]);
});

test('a picture in a nested group is scaled through every group holding it', async () => {
    // The outer group shows its children at their size; the nested one, 100 by 50 in the outer's
    // coordinates, spans 400 by 200 of its own: a quarter
    const nested = nestedGroup(pic('rId_image2', 200, 100), 100, 50, 400, 200);
    const inner = pic('rId_image1', 60, 30) + nested;
    const { doc, parsed } = await convertBody(p(drawingRun(group(inner, 200, 100), 200, 100) + r('Kaşe')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 60, height: 30 }, { data: TWO, width: 50, height: 25 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Kaşe'] }]);
});

test('a drawing canvas of two pictures writes both at their own sizes and reports the canvas', async () => {
    const { doc, parsed } = await convertBody(p(canvasRun(pic('rId_image1', 90, 45) + pic('rId_image2', 40, 80), 300, 200) + r('Tuval')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 90, height: 45 }, { data: TWO, width: 40, height: 80 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Tuval'] }]);
});

test('a group holding one picture writes it at its own size, with no note', async () => {
    const { doc, parsed } = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72), 216, 72), 216, 72) + r('Logo')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(plain(parsed.findings), []);
});

test('a grouped picture with no a:ext falls back to the drawing\'s wp:extent', async () => {
    const { doc } = await convertBody(p(drawingRun(group(pic('rId_image1') + pic('rId_image2', 36, 36), 100, 50), 100, 50)), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 100, height: 50 }, { data: TWO, width: 36, height: 36 }]);
});

test('a picture grouped with a text box keeps the textBoxes note alone; a line added to them adds groupedDrawings', async () => {
    const box = textBoxShape(p(r('Kutu metni')));
    const plainGroup = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72) + box, 216, 72), 216, 72) + r('Antet')), MEDIA);
    assert.deepEqual(images(plainGroup.doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(codes(plainGroup.parsed), ['textBoxes']);
    assert.match(plainGroup.content, /Kutu metni/);

    const withLine = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72) + box + line, 216, 72), 216, 72) + r('Antet')), MEDIA);
    assert.deepEqual(images(withLine.doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(codes(withLine.parsed), ['groupedDrawings', 'textBoxes']);
    assert.deepEqual(occurrences(withLine.parsed, 'groupedDrawings'), [atParagraph('Antet')]);
});

test('a text box grouped with a line, and no picture, keeps its text and reports the group, not unconvertedDrawing', async () => {
    const { doc, content, parsed } = await convertBody(p(drawingRun(group(textBoxShape(p(r('Kutu'))) + line, 200, 50), 200, 50) + r('Başlık')), MEDIA);
    assert.deepEqual(images(doc), []);
    assert.match(content, /Kutu/);
    assert.deepEqual(codes(parsed), ['groupedDrawings', 'textBoxes']);
});

test('a group of only lines and shapes is still unconvertedDrawing, not groupedDrawings', async () => {
    const { doc, parsed } = await convertBody(p(drawingRun(group(line + line, 200, 50), 200, 50) + r('Çizgiler')), MEDIA);
    assert.deepEqual(images(doc), []);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'unconvertedDrawing', count: 1, examples: ['Çizgiler'] }]);
});

test('a picture in a grouped text box is written once, with the text box\'s paragraphs', async () => {
    const box = textBoxShape(p(lonePicture('rId_image2', 30, 30)));
    const { doc, parsed } = await convertBody(p(r('Antet') + drawingRun(group(pic('rId_image1', 72, 72) + box, 216, 72), 216, 72)), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 30, height: 30 }]);
    assert.ok(!codes(parsed).includes('groupedDrawings'));
});

test('an anchored group is one floating drawing, however many pictures it holds', async () => {
    const inner = pic('rId_image1', 72, 72) + pic('rId_image2', 72, 72);
    const { doc, parsed } = await convertBody(p(drawingRun(group(inner, 216, 72), 216, 72, { anchor: true }) + r('Mühür')), MEDIA);
    assert.equal(images(doc).length, 2);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'groupedDrawings', count: 1, examples: ['Mühür'] },
        { code: 'floatingImages', count: 1, examples: ['Mühür'] }
    ]);
});

test('each grouped picture keeps its own crop', async () => {
    // No cropper runs here: the cropped picture is reported, once, and the other one isn't
    const cropped = pic('rId_image2', 72, 72, '<a:srcRect r="50000"/>');
    const { doc, parsed } = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72) + cropped, 216, 72), 216, 72) + r('Kırpık')), MEDIA);
    assert.equal(images(doc).length, 2);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'croppedImages', count: 1, examples: ['Kırpık'] },
        { code: 'groupedDrawings', count: 1, examples: ['Kırpık'] }
    ]);
});

test('a picture turned sideways in a group takes each axis\'s scale on its other side, then is written with its sides swapped', async () => {
    // The group doubles its children horizontally. A 100 by 40 picture turned 90 degrees shows
    // 40 wide and 100 tall in the group's coordinates, so 80 by 100 on the page.
    const { DocxParser, UdfGenerator } = loadConverter();
    const parser = new DocxParser();
    // A cropper that turns nothing, but gives back a PNG, so the turn counts as applied
    parser.cropImage = async () => PNG2;
    const inner = pic('rId_image1', 100, 40, '', ' rot="5400000"') + pic('rId_image1', 100, 40);
    const parsed = await parser.parse(await buildDocx(p(drawingRun(group(inner, 400, 100, 200, 100), 400, 100)), MEDIA));
    const blob = await new UdfGenerator().generate(parsed);
    const xml = await (await JSZip.loadAsync(await blob.arrayBuffer())).file('content.xml').async('string');
    const doc = new (new JSDOM('').window.DOMParser)().parseFromString(xml, 'application/xml');
    assert.deepEqual(images(doc), [{ data: TWO, width: 80, height: 100 }, { data: ONE, width: 200, height: 40 }]);

    // With no cropper the turn isn't applied: the picture is written unturned, at the scaled
    // sides it has before the turn, and reported
    const unturned = await convertBody(p(drawingRun(group(inner, 400, 100, 200, 100), 400, 100) + r('Dik')), MEDIA);
    assert.deepEqual(images(unturned.doc), [{ data: ONE, width: 100, height: 80 }, { data: ONE, width: 200, height: 40 }]);
    assert.ok(codes(unturned.parsed).includes('rotatedImages'));
});

test('a Word-saved canvas (mc:Choice Requires="wpc") is read as DrawingML, not its VML fallback', async () => {
    const choice = `<w:drawing><wp:inline>${size('extent', 300, 200)}<a:graphic><a:graphicData uri="${WPC}">` +
        canvas(pic('rId_image1', 72, 72) + pic('rId_image2', 36, 36)) + '</a:graphicData></a:graphic></wp:inline></w:drawing>';
    const fallback = '<w:pict><v:shape style="width:300pt;height:200pt"><v:imagedata r:id="rId_image1"/></v:shape></w:pict>';
    const run = `<w:r><mc:AlternateContent xmlns:wpc="${WPC}"><mc:Choice Requires="wpc">${choice}</mc:Choice>` +
        `<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent></w:r>`;
    const { doc, parsed } = await convertBody(p(run + r('Tuval')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 36, height: 36 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Tuval'] }]);
});

test('a canvas\'s background bitmap and a picture\'s fill overlay are not pictures of their own', async () => {
    const background = '<wpc:bg><a:blipFill><a:blip r:embed="rId_image2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></wpc:bg>';
    const overlay = pic('rId_image1', 36, 36).replace('<a:prstGeom prst="rect"/>', '<a:prstGeom prst="rect"/><a:effectLst><a:fillOverlay blend="mult">' +
        '<a:blipFill><a:blip r:embed="rId_image2"/></a:blipFill></a:fillOverlay></a:effectLst>');
    const inner = `<wpc:wpc xmlns:wpc="${WPC}">${background}<wpc:whole/>${pic('rId_image1', 72, 72)}${overlay}</wpc:wpc>`;
    const { doc, parsed } = await convertBody(p(drawingRun(inner, 300, 200, { uri: WPC }) + r('Arka plan')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: ONE, width: 36, height: 36 }]);
    assert.ok(codes(parsed).includes('groupedDrawings'));
});

test('a group inside an mc:AlternateContent in a:graphicData is still a group', async () => {
    const wrapped = `<mc:AlternateContent xmlns:wpg="${WPG}"><mc:Choice Requires="wpg">` +
        group(pic('rId_image1', 72, 72) + pic('rId_image2', 36, 36), 216, 72) + '</mc:Choice></mc:AlternateContent>';
    const { doc, parsed } = await convertBody(p(drawingRun(wrapped, 216, 72) + r('Sarılı')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 36, height: 36 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Sarılı'] }]);
});

test('a grouped shape whose only picture is in the unread branch is a shape left out', async () => {
    const shape = '<wps:wsp><mc:AlternateContent><mc:Choice Requires="wps"><wps:spPr><a:prstGeom prst="rect"/></wps:spPr></mc:Choice>' +
        '<mc:Fallback><wps:spPr><a:blipFill><a:blip r:embed="rId_image2"/></a:blipFill></wps:spPr></mc:Fallback></mc:AlternateContent><wps:bodyPr/></wps:wsp>';
    const { doc, parsed } = await convertBody(p(drawingRun(group(pic('rId_image1', 72, 72) + shape, 216, 72), 216, 72) + r('Kutu')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Kutu'] }]);
});

test('a grouped picture thinner than half a point is written 1 point wide, not at the group\'s size', async () => {
    const { doc } = await convertBody(p(drawingRun(group(pic('rId_image1', 0.4, 36), 220, 100), 220, 100)), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 1, height: 36 }]);
});

test('a group in a table cell is located at its table, row and cell', async () => {
    const run = drawingRun(group(pic('rId_image1', 72, 72) + line, 216, 72), 216, 72);
    const { doc, parsed } = await convertBody(tbl([p(r('Sol')), p(run + r('Sağ'))]), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }]);
    assert.deepEqual(occurrences(parsed, 'groupedDrawings'), [{ example: 'Sağ', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }]);
});

test('a lone picture keeps its wp:extent size whatever its own a:ext', async () => {
    const { doc, parsed } = await convertBody(p(lonePicture('rId_image1', 216, 72)), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 216, height: 72 }]);
    assert.deepEqual(plain(parsed.findings), []);
});

// VML groups (v:group), as older Word versions write them: each shape is sized through the group

const vmlGroup = (inner, style = 'width:200pt;height:100pt') => `<w:r><w:pict><v:group style="${style}" coordsize="2000,1000">${inner}</v:group></w:pict></w:r>`;
// Word positions every shape of a group absolutely within it, whether the group floats or not
const vmlImage = (rId, style) => `<v:shape type="#_x0000_t75" style="position:absolute;${style}"><v:imagedata r:id="${rId}"/></v:shape>`;
const vmlLine = '<v:line from="0,0" to="2000,0"/>';

test('a VML group of two pictures and a line writes both pictures at their group-scaled sizes and reports the group', async () => {
    const inner = vmlImage('rId_image1', 'width:1000;height:500') + vmlImage('rId_image2', 'left:1000;width:500;height:1000') + vmlLine;
    const { doc, parsed } = await convertBody(p(vmlGroup(inner) + r('Eski antet')), MEDIA);
    assert.deepEqual(images(doc), [{ data: ONE, width: 100, height: 50 }, { data: TWO, width: 50, height: 100 }]);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Eski antet'] }]);

    // Positioned, the group is also one floating drawing
    const floating = await convertBody(p(vmlGroup(inner, 'position:absolute;width:200pt;height:100pt') + r('Eski antet')), MEDIA);
    assert.equal(images(floating.doc).length, 2);
    assert.deepEqual(findingSummaries(floating.parsed.findings), [
        { code: 'groupedDrawings', count: 1, examples: ['Eski antet'] },
        { code: 'floatingImages', count: 1, examples: ['Eski antet'] }
    ]);
});

test('a VML group of one picture writes it with no note; a text box and a line, with no picture, report the group', async () => {
    const single = await convertBody(p(vmlGroup(vmlImage('rId_image1', 'width:1000;height:500')) + r('Tek')), MEDIA);
    assert.deepEqual(images(single.doc), [{ data: ONE, width: 100, height: 50 }]);
    assert.deepEqual(plain(single.parsed.findings), []);

    const box = `<v:shape style="width:1000;height:500"><v:textbox><w:txbxContent>${p(r('Kutu'))}</w:txbxContent></v:textbox></v:shape>`;
    const boxed = await convertBody(p(vmlGroup(box + vmlLine) + r('Başlık')), MEDIA);
    assert.match(boxed.content, /Kutu/);
    assert.ok(codes(boxed.parsed).includes('groupedDrawings'));
    assert.ok(!codes(boxed.parsed).includes('unconvertedDrawing'));
});

test('a VML drawing canvas\'s background shape is not a shape left out', async () => {
    // Word writes a VML canvas's own background as the group's first shape, with no picture
    const background = '<v:shape type="#_x0000_t75" style="position:absolute;left:0;top:0;width:2000;height:1000" ' +
        'o:preferrelative="f" xmlns:o="urn:schemas-microsoft-com:office:office"><v:fill o:detectmouseclick="t"/>' +
        '<v:path o:extrusionok="t" o:connecttype="none"/></v:shape>';
    const canvasRun = inner => `<w:r><w:pict><v:group editas="canvas" style="width:200pt;height:100pt" coordsize="2000,1000">${inner}</v:group></w:pict></w:r>`;
    const single = await convertBody(p(canvasRun(background + vmlImage('rId_image1', 'width:1000;height:500')) + r('Tuval')), MEDIA);
    assert.deepEqual(images(single.doc), [{ data: ONE, width: 100, height: 50 }]);
    assert.deepEqual(plain(single.parsed.findings), []);

    // A line on the canvas is still left out and reported
    const withLine = await convertBody(p(canvasRun(background + vmlImage('rId_image1', 'width:1000;height:500') + vmlLine) + r('Tuval')), MEDIA);
    assert.deepEqual(findingSummaries(withLine.parsed.findings), [{ code: 'groupedDrawings', count: 1, examples: ['Tuval'] }]);
});

// Headers and notes

const HEADER_PART = (inner, rels) => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner, rels });

test('a group in the header writes every picture in the header and reports the group there, not headersFooters', async () => {
    const run = drawingRun(group(pic('rIdLogo', 72, 72) + pic('rIdStamp', 36, 36) + line, 216, 72), 216, 72);
    const { doc, parsed } = await convertBody(p(r('Gövde')), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [HEADER_PART(p(run + r('Büro')), { rIdLogo: 'media/logo.png', rIdStamp: 'media/stamp.png' })],
        files: { 'word/media/logo.png': PNG, 'word/media/stamp.png': PNG2 }
    });
    assert.deepEqual(images(doc, 'header image'), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 36, height: 36 }]);
    assert.deepEqual(codes(parsed), ['groupedDrawings']);
    assert.deepEqual(occurrences(parsed, 'groupedDrawings'), [{ example: 'Büro', location: { kind: 'header' } }]);
});

test('a group in a footnote writes every picture in the note and reports the group at its reference', async () => {
    const footnoteRef = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>';
    const run = drawingRun(group(pic('rIdA', 72, 72) + pic('rIdB', 36, 36), 216, 72), 216, 72);
    const { doc, parsed } = await convertBody(p(r('Metin') + footnoteRef), {
        footnotes: { 1: p(footnoteMark + r(' Ek') + run) },
        footnoteRels: { rIdA: 'media/a.png', rIdB: 'media/b.png' },
        files: { 'word/media/a.png': PNG, 'word/media/b.png': PNG2 }
    });
    assert.deepEqual(images(doc), [{ data: ONE, width: 72, height: 72 }, { data: TWO, width: 36, height: 36 }]);
    assert.deepEqual(occurrences(parsed, 'groupedDrawings'),
        [{ example: 'Ek', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }]);
});

test('the turns and flips of a group are applied to its pictures, with their own', async () => {
    const turned = (graphic, attributes) => graphic.replace('<wpg:grpSpPr><a:xfrm>', `<wpg:grpSpPr><a:xfrm${attributes}>`);
    const { DocxParser } = loadConverter();
    const turnsOf = async body => {
        const parser = new DocxParser();
        const turns = [];
        parser.cropImage = async (bytes, format, crop, { rotation, flipH, flipV }) => {
            turns.push([rotation, flipH, flipV]);
            return new Uint8Array(PNG);
        };
        const parsed = await parser.parse(await buildDocx(p(r('Ek') + body), MEDIA));
        const image = JSON.parse(JSON.stringify(parsed.elements[0].runs)).find(item => item.type === 'image');
        return { turns, size: [image.width, image.height], codes: findingSummaries(parsed.findings).map(({ code }) => code) };
    };
    const inGroup = (groupAttributes, own = '') => drawingRun(turned(group(pic('rId_image1', 100, 50, '', own), 100, 50), groupAttributes), 100, 50);
    assert.deepEqual(await turnsOf(inGroup(' rot="5400000"')), { turns: [[90, false, false]], size: [50, 100], codes: [] });
    assert.deepEqual(await turnsOf(inGroup(' rot="5400000"', ' rot="16200000"')), { turns: [], size: [100, 50], codes: [] });
    assert.deepEqual(await turnsOf(inGroup(' flipH="1"')), { turns: [[0, true, false]], size: [100, 50], codes: [] });
    // Mirrored by the group, a turn to the right becomes one to the left
    assert.deepEqual(await turnsOf(inGroup(' flipH="1"', ' rot="5400000"')), { turns: [[270, true, false]], size: [50, 100], codes: [] });

    const vml = (groupStyle, style) => `<w:r><w:pict><v:group style="width:100pt;height:50pt;${groupStyle}" coordsize="200,100">` +
        `<v:shape style="position:absolute;width:200;height:100;${style}"><v:imagedata r:id="rId_image1"/></v:shape></v:group></w:pict></w:r>`;
    assert.deepEqual(await turnsOf(vml('rotation:90', '')), { turns: [[90, false, false]], size: [50, 100], codes: [] });
    assert.deepEqual(await turnsOf(vml('flip:x', 'rotation:180')), { turns: [[180, true, false]], size: [100, 50], codes: [] });
});
