const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody } = require('./helpers');

// Pictures and text Word shows that aren't an ordinary picture or text box: locked canvases, WordArt,
// SmartArt, signature lines, ink, shapes filled with a picture and pictures in equations. And what
// Word doesn't show: objects hidden in the Selection Pane, and boxes anchored in hidden text.

const p = inner => `<w:p>${inner}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const VANISH = '<w:vanish/>';
const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const PNG2 = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x02]);
const EMF = Buffer.concat([Buffer.from([0x01, 0x00, 0x00, 0x00]), Buffer.alloc(36), Buffer.from([0x20, 0x45, 0x4D, 0x46]), Buffer.alloc(8)]);
const MEDIA = { media: { 'image1.png': PNG, 'image2.png': PNG2 } };
const ONE = PNG.toString('base64');
const TWO = PNG2.toString('base64');

const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const PICTURE = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const LOCKED = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
const DIAGRAM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const EXT = '<a:ext cx="1524000" cy="1016000"/>';

/** A w:drawing of the graphic; docPr gives its wp:docPr more attributes */
const drawing = (uri, graphic, docPr = '') => `<w:drawing><wp:inline><wp:extent cx="1524000" cy="1016000"/><wp:docPr id="1" name="Nesne"${docPr}/>` +
    `<a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
const pic = (rId, cNvPr = '') => `<pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Resim"${cNvPr}/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/>${EXT}</a:xfrm></pic:spPr></pic:pic>`;
const wsp = (paragraphs, spPr = '', more = '') => `<wps:wsp><wps:spPr>${spPr}</wps:spPr>${more}<wps:txbx><w:txbxContent>${paragraphs}</w:txbxContent></wps:txbx></wps:wsp>`;
const OUTLINE = '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>';
const group = inner => `<wpg:wgp xmlns:wpg="${WPG}"><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>${EXT}<a:chOff x="0" y="0"/><a:chExt cx="1524000" cy="1016000"/></a:xfrm></wpg:grpSpPr>${inner}</wpg:wgp>`;
const run = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const pict = inner => `<w:pict xmlns:o="urn:schemas-microsoft-com:office:office">${inner}</w:pict>`;
const vmlPicture = (rId, style = '') => `<v:shape style="width:120pt;height:80pt;${style}" stroked="f"><v:imagedata r:id="${rId}"/></v:shape>`;

const plain = value => JSON.parse(JSON.stringify(value));
const notes = parsed => plain(parsed.findings).map(({ code, examples }) => [code, examples]);
const images = doc => [...doc.querySelectorAll('elements image')].map(image => image.getAttribute('imageData'));
/** The text as written, without the characters standing for pictures and empty lines */
const lines = parsed => plain(parsed.elements).map(({ runs = [] }) => runs.map(item => (item.type === 'image' ? (item.data ? '[resim]' : '') : item.text || '')).join(''));

const shape = (text, x = 0) => `<a:sp><a:nvSpPr><a:cNvPr id="3" name="Kutu"/></a:nvSpPr><a:spPr><a:xfrm><a:off x="${x}" y="0"/>${EXT}</a:xfrm></a:spPr>` +
    `<a:txSp><a:txBody><a:bodyPr/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"/><a:t>${text}</a:t></a:r></a:p></a:txBody></a:txSp></a:sp>`;
const lockedPic = rId => `<a:pic><a:nvPicPr><a:cNvPr id="2" name="Resim"/></a:nvPicPr><a:blipFill><a:blip r:embed="${rId}"/></a:blipFill><a:spPr><a:xfrm><a:off x="0" y="0"/>${EXT}</a:xfrm></a:spPr></a:pic>`;
const lockedCanvas = inner => drawing(LOCKED, `<lc:lockedCanvas xmlns:lc="${LOCKED}"><a:nvGrpSpPr/><a:grpSpPr><a:xfrm><a:off x="0" y="0"/>${EXT}<a:chOff x="0" y="0"/><a:chExt cx="1524000" cy="1016000"/></a:xfrm></a:grpSpPr>${inner}</lc:lockedCanvas>`);

test('a group pasted from another program (a locked canvas) keeps all its pictures and its text', async () => {
    const { doc, parsed } = await convertBody(p(r('Önce') + run(lockedCanvas(lockedPic('rId_image1') + lockedPic('rId_image2') + shape('KUTU METNİ')))) + p(r('Sonra')), MEDIA);
    assert.deepEqual(images(doc), [ONE, TWO]);
    assert.deepEqual(lines(parsed), ['Önce[resim][resim]', 'KUTU METNİ', 'Sonra']);
    const box = plain(parsed.elements[1]);
    assert.equal(box.alignment, 'center');
    assert.deepEqual([box.runs[0].bold, box.runs[0].fontSize], [true, 14]);
    assert.deepEqual(notes(parsed), [['groupedDrawings', ['Önce']], ['textBoxes', ['KUTU METNİ']]]);

    // Only text, or only a shape
    const text = await convertBody(p(r('Önce') + run(lockedCanvas(shape('Yalnız metin')))), MEDIA);
    assert.deepEqual(lines(text.parsed), ['Önce', 'Yalnız metin']);
    assert.deepEqual(notes(text.parsed), [['textBoxes', ['Yalnız metin']]]);
    const bare = await convertBody(p(r('Önce') + run(lockedCanvas('<a:cxnSp><a:spPr/></a:cxnSp>'))), MEDIA);
    assert.deepEqual(notes(bare.parsed), [['unconvertedDrawing', ['Önce']]]);
});

test('several pictures in a drawing that isn\'t a known group are all written, and reported', async () => {
    const { doc, parsed } = await convertBody(p(r('Ek') + run(drawing('urn:example:unknown', `<x:kap xmlns:x="urn:example:unknown">${pic('rId_image1')}${pic('rId_image2')}</x:kap>`))), MEDIA);
    assert.deepEqual(images(doc), [ONE, TWO]);
    assert.deepEqual(notes(parsed), [['groupedDrawings', ['Ek']]]);
});

test('a text box anchored in hidden text is left out with it, in the body, a cell and by style, and its text quoted', async () => {
    const box = run(drawing(WPS, wsp(p(r('Kutu metni')))), VANISH);
    const { parsed, content } = await convertBody(p(r('Metin') + box), MEDIA);
    assert.deepEqual(lines(parsed), ['Metin']);
    assert.deepEqual(notes(parsed), [['hiddenText', ['Kutu metni']]]);
    assert.ok(!content.includes('Kutu'));

    const cell = await convertBody(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(r('Hücre') + box)}</w:tc></w:tr></w:tbl>`, MEDIA);
    assert.ok(cell.content.includes('Hücre') && !cell.content.includes('Kutu'));
    assert.deepEqual(notes(cell.parsed), [['hiddenText', ['Kutu metni']]]);

    const styled = await convertBody(p(r('Metin') + box.replace(VANISH, '<w:rStyle w:val="Gizli"/>')),
        { ...MEDIA, styles: `<w:style w:type="character" w:styleId="Gizli"><w:name w:val="Gizli"/><w:rPr>${VANISH}</w:rPr></w:style>` });
    assert.deepEqual(lines(styled.parsed), ['Metin']);

    // Only the paragraph mark is hidden, or hiding is turned off: the box is shown
    for (const shown of [`<w:p><w:pPr><w:rPr>${VANISH}</w:rPr></w:pPr>${r('Metin')}${box.replace(`<w:rPr>${VANISH}</w:rPr>`, '')}</w:p>`,
        p(r('Metin') + box.replace(VANISH, '<w:vanish w:val="0"/>'))]) {
        const { parsed: kept } = await convertBody(shown, MEDIA);
        assert.ok(lines(kept).some(line => line.includes('Kutu metni')), JSON.stringify(lines(kept)));
    }
});

test('ink Word stores a picture of is written as that picture, and as unconverted when there is none', async () => {
    const ink = '<w14:contentPart xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" r:id="rIdInk"/>';
    const choice = fallback => run('<mc:AlternateContent><mc:Choice Requires="wpg" xmlns:wpg="' + WPG + `">${drawing(WPG, group(ink))}</mc:Choice>${fallback}</mc:AlternateContent>`);
    const { doc, parsed } = await convertBody(p(r('İmza') + choice(`<mc:Fallback>${pict(vmlPicture('rId_image1'))}</mc:Fallback>`)), MEDIA);
    assert.deepEqual(images(doc), [ONE]);
    assert.deepEqual(notes(parsed), []);

    const bare = await convertBody(p(r('İmza') + choice('<mc:Fallback/>')), MEDIA);
    assert.deepEqual(images(bare.doc), []);
    assert.deepEqual(notes(bare.parsed), [['unconvertedDrawing', ['İmza']]]);

    // A choice with a picture of its own is still the one read
    const own = await convertBody(p(r('İmza') + choice(`<mc:Fallback>${pict(vmlPicture('rId_image1'))}</mc:Fallback>`).replace(ink, ink + pic('rId_image2'))), MEDIA);
    assert.deepEqual(images(own.doc), [TWO]);
});

test('an empty box that can be seen, such as a drawn tick box, is reported and adds no empty line; an invisible one isn\'t', async () => {
    const cases = [
        ['outline', drawing(WPS, wsp(p(''), OUTLINE)), true],
        ['only spaces', drawing(WPS, wsp(p(r('  ')), OUTLINE)), true],
        ['outline of its style', drawing(WPS, wsp(p(''), '', '<wps:style><a:lnRef idx="2"/><a:fillRef idx="0"/></wps:style>')), true],
        ['no outline or fill', drawing(WPS, wsp(p(''), '<a:noFill/><a:ln><a:noFill/></a:ln>', '<wps:style><a:lnRef idx="2"/><a:fillRef idx="1"/></wps:style>')), false],
        ['white', drawing(WPS, wsp(p(''), '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln>')), false],
        ['VML', pict(`<v:rect style="width:10pt;height:10pt"><v:textbox><w:txbxContent>${p('')}</w:txbxContent></v:textbox></v:rect>`), true],
        ['VML, not drawn', pict(`<v:rect style="width:10pt;height:10pt" stroked="f" filled="f"><v:textbox><w:txbxContent>${p('')}</w:txbxContent></v:textbox></v:rect>`), false]
    ];
    for (const [name, box, reported] of cases) {
        const { parsed } = await convertBody(p(r('Evet ') + run(box) + r('Hayır')) + p(r('Sonra')), MEDIA);
        assert.deepEqual(lines(parsed), ['Evet Hayır', 'Sonra'], name);
        assert.deepEqual(notes(parsed), reported ? [['unconvertedDrawing', ['Evet Hayır']]] : [], name);
    }
});

test('a box holding only an empty table, a note reference or a non-breaking hyphen isn\'t reported as left out', async () => {
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('')}</w:tc></w:tr></w:tbl>${p('')}`;
    for (const [name, inner] of [['table', table], ['note', p(run('<w:footnoteReference w:id="1"/>'))], ['hyphen', p(run('<w:noBreakHyphen/>'))]]) {
        const { parsed } = await convertBody(p(r('Evet') + run(drawing(WPS, wsp(inner, OUTLINE)))),
            { ...MEDIA, footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r('Dipnot')) } });
        assert.ok(!notes(parsed).some(([code]) => code === 'unconvertedDrawing'), name);
    }
});

test('objects hidden in the Selection Pane are left out and reported as hidden content', async () => {
    const cases = [
        ['picture', drawing(PICTURE, pic('rId_image1'), ' hidden="1"'), ''],
        ['text box', drawing(WPS, wsp(p(r('Gizli kutu'))), ' hidden="1"'), 'Gizli kutu'],
        ['VML picture', pict(vmlPicture('rId_image1', 'visibility:hidden')), ''],
        ['VML group', pict(`<v:group style="width:100pt;height:100pt;visibility:hidden">${vmlPicture('rId_image1')}</v:group>`), '']
    ];
    for (const [name, object, text] of cases) {
        const { doc, parsed } = await convertBody(p(r('Metin') + run(object)), MEDIA);
        assert.deepEqual(images(doc), [], name);
        assert.deepEqual(lines(parsed), ['Metin'], name);
        assert.deepEqual(plain(parsed.findings), [{ code: 'hiddenText', count: 1, examples: text ? [text] : [],
            occurrences: [{ example: text, location: { kind: 'paragraph', paragraph: 1 } }] }], name);
    }
    // One member of a group, with the rest shown
    const some = await convertBody(p(r('Metin') + run(drawing(WPG, group(pic('rId_image1') + pic('rId_image2', ' hidden="1"'))))), MEDIA);
    assert.deepEqual(images(some.doc), [ONE]);
    assert.deepEqual(notes(some.parsed).map(([code]) => code), ['hiddenText']);
    // In a note
    const note = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'),
        { ...MEDIA, footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r('Dipnot') + run(drawing(WPS, wsp(p(r('Gizli kutu'))), ' hidden="1"'))) } });
    assert.ok(!note.content.includes('Gizli'));
    assert.deepEqual(notes(note.parsed).find(([code]) => code === 'hiddenText'), ['hiddenText', ['Gizli kutu']]);
    // In a header holding nothing else
    const header = await convertBody(p(r('Metin')), { ...MEDIA, sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(run(drawing(WPS, wsp(p(r('Gizli kutu'))), ' hidden="1"'))) }] });
    assert.ok(!header.content.includes('Gizli'));
    assert.deepEqual(notes(header.parsed), [['hiddenText', ['Gizli kutu']]]);
});

test('VML WordArt keeps its words, line by line; a watermark, a shape type and a text path turned off aren\'t text', async () => {
    const wordArt = (textpath, attributes = 'id="WordArt1"') => run(pict(`<v:shape ${attributes} style="width:300pt;height:40pt">${textpath}</v:shape>`));
    const { parsed } = await convertBody(p(r('Önce') + wordArt('<v:textpath style="font-family:&quot;Arial&quot;;font-size:20pt;font-weight:bold" string="İCRA MÜDÜRLÜĞÜNE&#10;ANKARA"/>')) + p(r('Sonra')), MEDIA);
    assert.deepEqual(lines(parsed), ['Önce', 'İCRA MÜDÜRLÜĞÜNE', 'ANKARA', 'Sonra']);
    const [first] = plain(parsed.elements[1].runs);
    assert.deepEqual([first.fontFamily, first.fontSize, first.bold], ['Arial', 20, true]);
    assert.deepEqual(notes(parsed), [['textBoxes', ['İCRA MÜDÜRLÜĞÜNE']]]);

    for (const other of [wordArt('<v:textpath on="f" string="KAPALI"/>'), wordArt('<v:textpath string="TASLAK"/>', 'id="PowerPlusWaterMarkObject1"'),
        run(pict('<v:shapetype id="_x0000_t136"><v:textpath on="t" string="TÜR"/></v:shapetype>' + vmlPicture('rId_image1')))]) {
        const { content } = await convertBody(p(r('Metin') + other), MEDIA);
        assert.ok(!/KAPALI|TASLAK|TÜR/.test(content), content);
    }

    // The shape's fill colors the letters, so it isn't taken for what is behind them
    const dark = await convertBody(p(r('Önce') + run(pict('<v:shape id="WordArt2" fillcolor="black" style="width:300pt;height:40pt"><v:textpath string="DİLEKÇE"/></v:shape>'))),
        { ...MEDIA, styles: '<w:docDefaults><w:rPrDefault><w:rPr><w:color w:val="FFFFFF"/></w:rPr></w:rPrDefault></w:docDefaults>' });
    assert.ok(!dark.xml.includes('background='));
});

test('every picture of a w:pict is written, and a shape beside one reported', async () => {
    const two = await convertBody(p(r('Ek') + run(pict(vmlPicture('rId_image1') + vmlPicture('rId_image2')))), MEDIA);
    assert.deepEqual(images(two.doc), [ONE, TWO]);
    assert.deepEqual(notes(two.parsed), []);
    const line = await convertBody(p(r('Ek') + run(pict(vmlPicture('rId_image1') + '<v:line from="0,0" to="100pt,0"/>'))), MEDIA);
    assert.deepEqual(images(line.doc), [ONE]);
    assert.deepEqual(notes(line.parsed), [['unconvertedDrawing', ['Ek']]]);
});

test('a VML shape filled with a picture shows it, with its text; a tiled texture is only reported', async () => {
    const filled = (fill, attributes = '') => run(pict(`<v:rect style="width:120pt;height:80pt"${attributes}><v:fill r:id="rId_image1" ${fill}/>` +
        `<v:textbox><w:txbxContent>${p(r('Kutu'))}</w:txbxContent></v:textbox></v:rect>`));
    const frame = await convertBody(p(r('Metin') + filled('type="frame"')), MEDIA);
    assert.deepEqual(images(frame.doc), [ONE]);
    assert.deepEqual(notes(frame.parsed), [['textBoxes', ['Kutu']]]);
    const tile = await convertBody(p(r('Metin') + filled('type="tile"')), MEDIA);
    assert.deepEqual(images(tile.doc), []);
    assert.deepEqual(notes(tile.parsed), [['unconvertedDrawing', ['Metin']], ['textBoxes', ['Kutu']]]);
    const off = await convertBody(p(r('Metin') + filled('type="frame"', ' filled="f"')), MEDIA);
    assert.deepEqual(images(off.doc), []);
    assert.deepEqual(notes(off.parsed), [['textBoxes', ['Kutu']]]);
});

test('pictures and picture fills of one w:pict are written in document order', async () => {
    const fill = '<v:rect style="width:50pt;height:50pt"><v:fill r:id="rId_image2" type="frame"/></v:rect>';
    const first = await convertBody(p(run(pict(fill + vmlPicture('rId_image1')))), MEDIA);
    assert.deepEqual(images(first.doc), [TWO, ONE]);
    const last = await convertBody(p(run(pict(vmlPicture('rId_image1') + fill))), MEDIA);
    assert.deepEqual(images(last.doc), [ONE, TWO]);
});

test('the words of a SmartArt diagram are written in its order, and the diagram is still reported', async () => {
    const point = (id, text, attributes = '', more = '') => `<dgm:pt modelId="${id}" ${attributes}>${more}<dgm:t><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
    const link = (from, to, order) => `<dgm:cxn modelId="c${to}" srcId="${from}" destId="${to}" srcOrd="${order}" destOrd="0"/>`;
    const data = `<?xml version="1.0"?><dgm:dataModel xmlns:dgm="${DIAGRAM}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>` +
        point('0', 'kök', 'type="doc"') + point('2', 'Karar') + point('1', 'Dava') + point('3', 'Duruşma') + point('4', 'ok', 'type="sibTrans"') +
        point('5', '[Metin]', '', '<dgm:prSet phldr="1"/>') + `</dgm:ptLst><dgm:cxnLst>${link(0, 2, 1)}${link(0, 1, 0)}${link(1, 3, 0)}</dgm:cxnLst></dgm:dataModel>`;
    const diagram = run(drawing(DIAGRAM, `<dgm:relIds xmlns:dgm="${DIAGRAM}" r:dm="rId_data1" r:lo="x" r:qs="x" r:cs="x"/>`));
    const { parsed } = await convertBody(p(r('Süreç') + diagram) + p(r('Sonra')), { media: { 'data1.xml': Buffer.from(data) } });
    assert.deepEqual(lines(parsed), ['Süreç', 'Dava', 'Duruşma', 'Karar', 'Sonra']);
    assert.deepEqual(notes(parsed), [['unconvertedDrawing', ['Süreç']], ['textBoxes', ['Dava']]]);

    const without = await convertBody(p(r('Süreç') + diagram), MEDIA);
    assert.deepEqual(notes(without.parsed), [['unconvertedDrawing', ['Süreç']]]);

    // The data part in Strict form, and one that is cut off: what comes before the cut is kept and reported
    const converted = async text => (await convertBody(p(r('Süreç') + diagram), { media: { 'data1.xml': Buffer.from(text) } })).parsed;
    const strict = await converted(data.replace(/schemas\.openxmlformats\.org\/drawingml\/2006/g, 'purl.oclc.org/ooxml/drawingml'));
    assert.deepEqual(lines(strict), ['Süreç', 'Dava', 'Duruşma', 'Karar']);
    const cut = await converted(data.slice(0, data.indexOf('<dgm:pt modelId="1"')));
    assert.deepEqual(lines(cut), ['Süreç', 'Karar']);
    assert.deepEqual(notes(cut).map(([code]) => code), ['damagedParts', 'unconvertedDrawing', 'textBoxes']);
});

test('a signature line whose preview UYAP can\'t show keeps the signer\'s name and title', async () => {
    const line = rId => run(pict(`<v:shape style="width:192pt;height:96pt" stroked="f"><v:imagedata r:id="${rId}"/>` +
        '<o:signatureline id="{1}" isSignatureLine="t" o:suggestedsigner="Av. Ad Soyad" o:suggestedsigner2="Davacı Vekili" o:suggestedsigneremail="ornek@example.org"/></v:shape>'));
    const media = { ...MEDIA.media, 'line.emf': EMF };
    const emf = await convertBody(p(r('İmza') + line('rId_line')), { media });
    assert.deepEqual(lines(emf.parsed), ['İmza[resim]', 'Av. Ad Soyad', 'Davacı Vekili']);
    assert.deepEqual(notes(emf.parsed).map(([code]) => code), ['unsupportedImage', 'textBoxes']);
    const shown = await convertBody(p(r('İmza') + line('rId_image1')), { media });
    assert.deepEqual(lines(shown.parsed), ['İmza[resim]']);
    const missing = await convertBody(p(r('İmza') + line('rId_yok')), { media });
    assert.deepEqual(notes(missing.parsed).map(([code]) => code), ['missingImage', 'textBoxes']);
});

test('the second box of a linked pair isn\'t reported, unless the first is missing', async () => {
    const first = id => run(drawing(WPS, `<wps:wsp><wps:spPr>${OUTLINE}</wps:spPr><wps:txbx id="${id}"><w:txbxContent>${p(r('Uzun metin'))}</w:txbxContent></wps:txbx></wps:wsp>`));
    const second = run(drawing(WPS, `<wps:wsp><wps:spPr>${OUTLINE}</wps:spPr><wps:linkedTxbx id="4" seq="1"/></wps:wsp>`));
    const pair = await convertBody(p(r('Metin') + first(4)) + p(r('Devam') + second), MEDIA);
    assert.deepEqual(notes(pair.parsed), [['textBoxes', ['Uzun metin']]]);
    const alone = await convertBody(p(r('Metin') + first(3)) + p(r('Devam') + second), MEDIA);
    assert.deepEqual(notes(alone.parsed), [['unconvertedDrawing', ['Devam']], ['textBoxes', ['Uzun metin']]]);

    const vml = (id, style, text) => run(pict(`<v:shape id="${id}" style="width:50pt;height:50pt"><v:textbox${style}><w:txbxContent>${text}</w:txbxContent></v:textbox></v:shape>`));
    const old = await convertBody(p(r('Metin') + vml('k1', ' style="mso-next-textbox:#k2"', p(r('Uzun metin')))) + p(r('Devam') + vml('k2', '', '')), MEDIA);
    assert.deepEqual(notes(old.parsed), [['textBoxes', ['Uzun metin']]]);
});

test('a picture in an equation is written after its text, in the body and in a note', async () => {
    const equation = `<m:oMath><m:r><m:t>x=</m:t></m:r><m:r>${drawing(PICTURE, pic('rId_image1'))}</m:r></m:oMath>`;
    const { doc, parsed } = await convertBody(p(r('Formül ') + equation) + p(`<m:oMath><m:r>${drawing(PICTURE, pic('rId_image2'))}</m:r></m:oMath>`), MEDIA);
    assert.deepEqual(images(doc), [ONE, TWO]);
    assert.deepEqual(lines(parsed), ['Formül x=[resim]', '[resim]']);
    const note = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'),
        { ...MEDIA, footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + equation) }, footnoteRels: { rId_image1: 'media/image1.png' } });
    assert.deepEqual(images(note.doc), [ONE]);
});
