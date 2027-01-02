const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, compositeFont, convertPdf, numberOf } = require('./helpers/pdf');

// Text a PDF holds but its page doesn't show: in the color it stands on, typed over, clipped or masked
// away. None of it may show in the UDF, and what shows on the page may not be taken for it

const BEFORE = 'Davacı vekili dilekçesini süresinde sunmuştur.';
const AFTER = 'Sonraki cümle herkesçe okunur.';
const SECRET = 'Gizli tanık Ayşe';
const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const texts = ({ parsed }) => Array.from(parsed.elements, element => (element.type === 'paragraph' ? textOf(element) : `<${element.type}>`)).filter(text => text !== '');

/** A page with a line at 200 between two others, and what `draw` puts there */
async function convert(draw, resources) {
    const page = new PdfPage().text(72, 100, BEFORE);
    draw(page);
    page.text(72, 300, AFTER);
    return convertPdf(buildPdf([page], resources));
}
const without = async (draw, resources) => {
    const result = await convert(draw, resources);
    assert.ok(!result.content.includes('Gizli'), result.content);
    assert.ok(!JSON.stringify(result.parsed.findings).includes('Ayşe'));
    assert.ok(result.codes.includes('pdfCoveredText'), result.codes.join(' '));
    assert.ok(result.content.includes(BEFORE) && result.content.includes(AFTER));
    return result;
};

test('text in the color of the area or picture it stands on is left out, light colors too', async () => {
    const white = { color: '1 1 1' };
    const cases = [
        page => page.fill(60, 180, 300, 210, '0.95 0.92 0.82').text(72, 200, SECRET, { color: '0.95 0.92 0.82' }),
        page => page.fill(60, 180, 300, 210, '1 0.65 0').text(72, 200, SECRET, { color: '1 0.65 0' }),
        // A white area over a dark one
        page => page.fill(60, 150, 400, 250, '0 0 0.4').fill(66, 180, 300, 210, '1 1 1').text(72, 200, SECRET, white),
        // White pictures, one with a scanner's noise
        page => page.picture(60, 180, 300, 210, { gray: () => 255 }).text(72, 200, SECRET, white),
        page => page.picture(0, 150, 595.28, 250, { gray: (x, y) => 250 + (x * 7 + y * 3) % 6 }).text(72, 200, SECRET, white)
    ];
    for (const draw of cases) await without(draw);
});

test('light text that can be read on what it stands on is written', async () => {
    const cases = [
        page => page.fill(60, 180, 300, 210, '0 0 0.4').text(72, 200, SECRET, { color: '1 1 1' }),
        page => page.picture(60, 180, 300, 210, { gray: () => 40 }).text(72, 200, SECRET, { color: '1 1 1' }),
        // A dark layer that lets half of a white area through
        page => page.fill(60, 180, 300, 210, '1 1 1').raw('q /Half gs').fill(60, 180, 300, 210, '0 0 0').raw('Q').text(72, 200, SECRET, { color: '1 1 1' }),
        page => page.fill(60, 180, 300, 210, '1 1 1').text(72, 200, SECRET, { color: '0.75 0.75 0.75' }),
        // Pale, but it can be made out
        page => page.fill(60, 180, 300, 210, '1 1 1').text(72, 200, SECRET, { color: '0.94 0.94 0.94' }),
        // White with an outline that shows
        page => page.fill(60, 180, 300, 210, '1 1 1').raw('0 0 0 RG 0.4 w').text(72, 200, SECRET, { color: '1 1 1', mode: 2 })
    ];
    for (const draw of cases) {
        const result = await convert(draw, { resources: '/ExtGState << /Half << /ca 0.5 >> >>' });
        assert.ok(result.content.includes(SECRET), draw.toString());
        assert.ok(!result.codes.includes('pdfCoveredText'));
    }
});

test('white text in a frame on bare paper stays white', async () => {
    const result = await convert(page => page.raw(`0 0 0 RG 1 w 60 ${page.height - 215} 240 40 re S 60 ${page.height - 215} m 300 ${page.height - 175} l S`).text(72, 200, SECRET, { color: '1 1 1' }));
    // The frame is a table of one cell
    const [, run] = JSON.stringify(result.parsed.elements).match(/(\{[^{}]*Gizli tanık[^{}]*\})/);
    assert.equal(JSON.parse(run).color.toUpperCase(), '#FFFFFF');
});

test('several bars drawn at once hide what is under each, down to a single letter; a grid of thin lines hides nothing', async () => {
    const bars = paint => page => page.text(72, 200, 'Daire no 7 olan konutta M ile görüşüldü')
        .raw(`${paint} rg 117 ${page.height - 203} 6.2 13 re 201 ${page.height - 203} 11 13 re f`);
    const { content } = await convert(bars('0 0 0'));
    assert.match(content, /Daire no ?█ olan konutta █ ?ile görüşüldü/);
    const white = await convert(bars('1 1 1'));
    assert.match(white.content, /Daire no +olan konutta +ile görüşüldü/);
    const grid = await convert(page => page.text(72, 200, SECRET).raw(`0 0 0 rg 60 ${page.height - 210} 240 1 re 60 ${page.height - 185} 240 1 re 60 ${page.height - 210} 1 26 re 299 ${page.height - 210} 1 26 re f`));
    assert.ok(grid.content.includes(SECRET));
});

test('a name typed over with solid blocks is left out; blocks beside letters hide nothing', async () => {
    const map = Object.fromEntries(Array.from('█■', char => [numberOf(char), char]));
    const { font, objects } = compositeFont(map);
    const resources = { fonts: { C: font }, objects };
    const name = Array.from(SECRET);
    const { content } = await without(page => {
        page.text(72, 200, 'Tanık');
        name.forEach((char, i) => page.text(110 + i * 6, 200, char).codes(110 + i * 6, 200, [numberOf('█')]));
        page.text(220, 200, 'dinlendi');
    }, resources);
    assert.match(content, /Tanık →?\t?█+ ?\t?dinlendi/);
    const bullets = await convert(page => page.codes(72, 200, [numberOf('■')]).text(82, 200, SECRET).codes(190, 200, Array(4).fill(numberOf('█'))).codes(190, 200, Array(4).fill(numberOf('█'))), resources);
    assert.match(bullets.content, /■ ?Gizli tanık Ayşe\s*█{4}(?!█)/);
    assert.ok(!bullets.codes.includes('pdfCoveredText'));
});

test('letters of a font that draws them as black rectangles hide what they are typed over', async () => {
    const font = '<< /Type /Font /Subtype /Type3 /FontBBox [0 -200 500 900] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 97 /LastChar 97 /Widths [500] ' +
        '/Encoding << /Differences [97 /a] >> /CharProcs << /a @glyph >> /Resources << >> >>';
    const objects = { glyph: { dictionary: '', data: '500 0 0 -200 500 900 d1 0 -200 500 1100 re f' } };
    const { content } = await without(page => page.text(72, 200, SECRET).codes(72, 200, Array(16).fill(97), { bytes: 1 }), { fonts: { C: font }, objects });
    assert.match(content, /█{8}/);
    assert.ok(!content.includes('aaa'));
});

const cell = (data, more = '/BBox [0 0 10 10] /XStep 10 /YStep 10') => ({ dictionary: `/PatternType 1 /PaintType 1 /TilingType 1 ${more} /Resources << >>`, data });
const painted = page => page.text(72, 200, SECRET).raw(`q /Pattern cs /Ti scn 60 ${page.height - 212} 240 30 re f Q`);

test('a pattern without gaps hides the text under it; one with gaps is reported or taken for hatching', async () => {
    const resources = tile => ({ objects: { tile }, resources: '/Pattern << /Ti @tile >>' });
    await without(painted, resources(cell('0.2 g 0 0 10 10 re f 0.4 g 2 2 4 4 re f')));
    const partly = await convert(painted, resources(cell('0.2 g 0 0 10 10 re f', '/BBox [0 0 10 10] /XStep 12 /YStep 10')));
    assert.ok(partly.content.includes(SECRET));
    assert.ok(partly.codes.includes('pdfFadedText'));
    const hatching = await convert(painted, resources(cell('0 G 0.5 w 0 0 m 10 10 l S')));
    assert.ok(hatching.content.includes(SECRET));
    assert.ok(!hatching.codes.includes('pdfFadedText') && !hatching.codes.includes('pdfCoveredText'));
});

test('letters outside the shape they are clipped to aren\'t written, those that show in part are', async () => {
    const up = y => 841.89 - y;
    // A triangle beside the text, and one with two rectangles that let some of it show
    const beside = await convert(page => page.raw(`q 300 ${up(100)} m 60 ${up(210)} l 60 ${up(209)} l h W n`).text(72, 150, SECRET).raw('Q'));
    assert.deepEqual(texts(beside), [BEFORE, AFTER]);
    const partly = await convert(page => page.raw(`q 60 ${up(210)} 42 30 re 180 ${up(210)} 100 30 re W n`).text(72, 200, 'Gizli tanık Ayşe burada dinlendi').raw('Q'));
    assert.match(partly.content, /Gizli\s*rada dinlendi|Gizli\s*burada dinlendi/);
    assert.ok(partly.codes.includes('pdfCutText'));
    const whole = await convert(page => page.raw(`q 60 ${up(215)} m 320 ${up(214)} l 320 ${up(180)} l 60 ${up(181)} l h W n`).text(72, 200, SECRET).raw('Q'));
    assert.ok(whole.content.includes(SECRET));
    assert.ok(!whole.codes.includes('pdfCutText'));
});

test('text cut off at the edge of a cell is reported, not text drawn again beside it', async () => {
    const up = y => 841.89 - y;
    const clipped = (x0, x1, text) => page => page.raw(`q ${x0} ${up(210)} ${x1 - x0} 30 re W n`).text(72, 200, text).raw('Q');
    const text = 'Kira ödemesi Bostancı şubesi';
    const cut = await convert(clipped(70, 172, text));
    assert.ok(cut.content.includes('Kira ödemesi') && !cut.content.includes('şubesi'));
    assert.ok(cut.codes.includes('pdfCutText'));
    assert.ok(!JSON.stringify(cut.parsed.findings).includes('şube'));
    const strips = await convert(page => { clipped(70, 172, text)(page); clipped(172, 300, text)(page); });
    assert.ok(strips.content.includes(text));
    assert.ok(!strips.codes.includes('pdfCutText'));
});

test('a number cut off at the page\'s edge is reported, also where only the text given for it names its digits', async () => {
    const up = y => 841.89 - y;
    // Browsers draw a list's "01-" so: the glyphs of a digit have no names of their own, but the text they stand for
    const { font, objects } = compositeFont({ [numberOf('-')]: '-' });
    const given = text => Array.from(text, digit => `/Span << /ActualText (${digit}) >> BDC <${numberOf(digit).toString(16).padStart(4, '0')}> Tj EMC`).join(' ');
    const item = page => page.raw(`BT /C 12 Tf 65 ${up(200)} Td ${given('02')} <${numberOf('-').toString(16).padStart(4, '0')}> Tj ET`).text(92, 200, 'Fikri haklar saklıdır.');
    const inside = async x0 => convert(page => { page.raw(`q ${x0} ${up(400)} 400 300 re W n`); item(page); page.raw('Q'); }, { fonts: { C: font }, objects });
    const cut = await inside(72.5);
    assert.ok(texts(cut).some(text => /^2-.*Fikri/.test(text)), texts(cut).join('|'));
    assert.ok(cut.codes.includes('pdfCutText'), cut.codes.join(' '));
    const whole = await inside(60);
    assert.ok(texts(whole).some(text => /^02-.*Fikri/.test(text)), texts(whole).join('|'));
    assert.ok(!whole.codes.includes('pdfCutText'));
});

test('text a transparency mask surely hides is left out; what one may hide is written and reported', async () => {
    const masked = (group, more = '') => ({
        objects: { mask: { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 596 842] /Group << /S /Transparency /CS /DeviceGray >> /Resources << /Shading << /Fade << /ShadingType 2 /ColorSpace /DeviceGray ' +
            '/Coords [0 0 596 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [0] /N 1 >> >> >> >>', data: group } },
        resources: `/ExtGState << /Mask << /SMask << /S /Luminosity /G @mask ${more} >> >> /Off << /SMask /None >> >>`
    });
    const draw = page => page.raw('q /Mask gs').text(72, 200, SECRET).raw('Q');
    await without(draw, masked('0 g 0 0 596 842 re f'));
    await without(draw, masked('1 g 0 700 596 142 re f'));
    for (const [group, isFaded] of [['1 g 0 0 596 842 re f', false], ['/Fade sh', true], ['0.5 g 0 0 596 842 re f', true]]) {
        const result = await convert(draw, masked(group));
        assert.ok(result.content.includes(SECRET), group);
        assert.equal(result.codes.includes('pdfFadedText'), isFaded, group);
        assert.ok(!result.codes.includes('pdfCoveredText'), group);
    }
    // A mask that starts out white
    const white = await convert(draw, masked('0 g 0 0 10 10 re f', '/BC [1]'));
    assert.ok(white.content.includes(SECRET) && !white.codes.includes('pdfCoveredText'));
});

test('the value of a form field without a look of its own is told in a note', async () => {
    const field = more => `/Subtype /Widget /FT /Tx /T (ad) /V (Deniz Ornek) /Rect [72 600 300 620] /DA (/T 12 Tf 0 g) ${more || '/F 4'}`;
    const convertField = more => convert(page => page.annotate(field(more)));
    const result = await convertField('');
    assert.deepEqual(Array.from(result.parsed.findings.find(({ code }) => code === 'pdfFormFields').occurrences, ({ example }) => example), ['ad: Deniz Ornek']);
    for (const more of ['/F 6', '/F 4 /Ff 8192']) assert.ok(!(await convertField(more)).codes.includes('pdfFormFields'), more);
    assert.ok(!(await convertField('/F 4 /V ()')).codes.includes('pdfFormFields'));
    // Drawn on the page itself, under the empty field; and a field with no size, which is a hidden one
    const drawn = await convert(page => page.text(74, 237, 'Deniz Ornek').annotate(field('')));
    assert.ok(!drawn.codes.includes('pdfFormFields'));
    const sizeless = await convert(page => page.annotate(field('').replace('[72 600 300 620]', '[0 0 0 0]')));
    assert.ok(!sizeless.codes.includes('pdfFormFields'));
});

test('a line printed twice at the very same place isn\'t bold, one a hair beside itself is', async () => {
    const isBold = async (...copies) => {
        const { parsed, content } = await convert(page => { for (const [across, mode = 0] of copies) page.text(72 + across, 200, SECRET, { mode }); });
        assert.equal(content.split(SECRET).length, 2);
        return parsed.elements.flatMap(({ runs }) => runs || []).find(({ text }) => text && text.includes('Gizli')).bold;
    };
    assert.ok(!(await isBold([0], [0])));
    assert.ok(!(await isBold([0], [0.05])));
    assert.ok(await isBold([0], [0.3]));
    assert.ok(await isBold([0], [0], [0.3]));
    assert.ok(await isBold([0], [0.3], [0.3]));
    assert.ok(await isBold([0], [0, 1]));
});

test('letters filled in one font and outlined in a Type 3 one, as browsers write thick text, are bold', async () => {
    const font = '<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 97 /LastChar 97 /Widths [500] ' +
        '/Encoding << /Differences [97 /a] >> /CharProcs << /a @glyph >> /Resources << >> >>';
    const objects = { glyph: { dictionary: '', data: '500 0 0 0 500 700 d1 50 0 m 450 0 l 250 600 l f' } };
    const { parsed } = await convert(page => page.text(72, 200, 'aaaaaa').codes(72, 200, Array(6).fill(97), { bytes: 1 }), { fonts: { C: font }, objects });
    const runs = parsed.elements.flatMap(({ runs: own }) => own || []).filter(({ text }) => text === 'aaaaaa');
    assert.deepEqual(Array.from(runs, ({ bold }) => bold), [true]);
});

test('white words on the bare page are reported, a stray white dot isn\'t', async () => {
    const white = await convert(page => page.text(72, 200, SECRET, { color: '1 1 1' }));
    assert.ok(white.content.includes(SECRET));
    assert.ok(white.codes.includes('pdfWhiteText') && !white.codes.includes('pdfCoveredText'));
    assert.ok(!JSON.stringify(white.parsed.findings).includes('Ayşe'));
    const cases = [
        page => page.text(72, 200, '.', { color: '1 1 1' }),
        page => page.fill(60, 180, 300, 210, '0 0 0.4').text(72, 200, SECRET, { color: '1 1 1' })
    ];
    for (const draw of cases) assert.ok(!(await convert(draw)).codes.includes('pdfWhiteText'), draw.toString());
});

test('text as dark as the picture it stands on is left out, if the picture is dark all around it', async () => {
    await without(page => page.picture(60, 180, 400, 210, { gray: () => 0 }).text(72, 200, SECRET));
    const cases = [
        // Light behind the top of the letters, light in stripes, and a photo of middling grey
        (x, y) => (y < 5 ? 250 : 0),
        x => (x % 2 ? 0 : 200),
        () => 90
    ];
    for (const gray of cases) {
        const result = await convert(page => page.picture(60, 188, 400, 206, { rows: 18, gray }).text(72, 200, SECRET));
        assert.ok(result.content.includes(SECRET), gray.toString());
        assert.ok(!result.codes.includes('pdfCoveredText'));
    }
});

test('text too transparent to be seen is left out; text that is only hard to see is written and reported', async () => {
    const at = opacity => [page => page.raw('q /Faint gs').text(72, 200, SECRET).raw('Q'), { resources: `/ExtGState << /Faint << /ca ${opacity} >> >>` }];
    await without(...at(0.01));
    await without(...at(0.03));
    const faint = await convert(...at(0.08));
    assert.ok(faint.content.includes(SECRET) && faint.codes.includes('pdfFadedText') && !faint.codes.includes('pdfCoveredText'));
    const pale = await convert(...at(0.3));
    assert.ok(pale.content.includes(SECRET) && !pale.codes.includes('pdfFadedText') && !pale.codes.includes('pdfCoveredText'));
    // Drawn faintly and again in full, it shows
    const twice = await convert(page => page.raw('q /Faint gs').text(72, 200, SECRET).raw('Q').text(72, 200, SECRET), { resources: '/ExtGState << /Faint << /ca 0.02 >> >>' });
    assert.equal(twice.content.split(SECRET).length, 2);
    assert.ok(!twice.codes.includes('pdfCoveredText'));
});

test('a pale watermark that isn\'t written isn\'t reported as written', async () => {
    const options = { resources: '/ExtGState << /Faint << /ca 0.1 >> >>' };
    const { codes } = await convert(page => page.raw('q /Faint gs').text(150, 500, 'TASLAK', { size: 60, angle: 45 }).raw('Q'), options);
    assert.ok(codes.includes('pdfRotatedText'));
    assert.ok(!codes.includes('pdfFadedText'));
});

test('letters of a font that draws nothing for them aren\'t written', async () => {
    const font = '<< /Type /Font /Subtype /Type3 /FontBBox [0 -200 500 900] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 97 /LastChar 98 /Widths [500 500] ' +
        '/Encoding << /Differences [97 /a /b] >> /CharProcs << /a @blank /b @drawn >> /Resources << >> >>';
    const objects = { blank: { dictionary: '', data: '500 0 d0 0 0 m 100 100 l n' }, drawn: { dictionary: '', data: '500 0 d0 60 w 100 0 m 100 700 l 400 300 l 100 0 l S' } };
    const { content } = await convert(page => page.codes(72, 200, [97, 97, 97, 98, 98], { bytes: 1 }), { fonts: { C: font }, objects });
    assert.ok(content.includes('bb') && !content.includes('aa'), content);
});

test('a white area over text hides it though the feet of the letters show; one over their lower half doesn\'t', async () => {
    const cover = (above, below) => page => page.text(72, 200, SECRET).fill(66, 200 - above, 300, 200 + below, '1 1 1');
    // Drawn 1 and 2 points too high for the text
    await without(cover(14, -1));
    await without(cover(14, -2));
    const half = await convert(cover(4, 6));
    assert.ok(half.content.includes(SECRET));
    assert.ok(half.codes.includes('pdfFadedText') && !half.codes.includes('pdfCoveredText'));
    // The colored line below, which reaches up to the feet of this one, covers none of it
    const near = await convert(cover(1.5, 12));
    assert.ok(near.content.includes(SECRET) && !near.codes.includes('pdfFadedText') && !near.codes.includes('pdfCoveredText'));
});

test('text in the color its gradient has there is left out, other text on it isn\'t', async () => {
    const gradient = (from, to) => ({
        resources: `/Pattern << /G << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [60 0 400 0] /Extend [true true] ` +
            `/Function << /FunctionType 2 /Domain [0 1] /C0 [${from}] /C1 [${to}] /N 1 >> >> >> >>`
    });
    const on = color => page => page.raw(`/Pattern cs /G scn 60 ${page.height - 215} 340 35 re f`).text(72, 200, SECRET, { color });
    await without(on('0 0 0.4'), gradient('0 0 0.4', '0 0 0.4'));
    await without(on('1 1 1'), gradient('1 1 1', '0.98 0.98 0.98'));
    const light = await convert(on('1 1 1'), gradient('0 0 0.4', '0 0.2 0.5'));
    assert.ok(light.content.includes(SECRET) && !light.codes.includes('pdfCoveredText'));
    // White that fades into the light end of one: no letters are taken out of its words
    const long = 'Bu satır soldan sağa doğru gittikçe soluklaşır ve sonunda okunmaz olur';
    const fading = await convert(page => page.raw(`/Pattern cs /G scn 60 ${page.height - 215} 460 35 re f`).text(72, 200, long, { color: '1 1 1' }), gradient('0 0 0.4', '1 1 1'));
    assert.ok(fading.content.includes(long) && fading.codes.includes('pdfFadedText') && !fading.codes.includes('pdfCoveredText'));
});

test('text its blend mode makes the color of the page is left out', async () => {
    const mixed = (mode, color, ground = null) => [page => {
        if (ground) page.fill(60, 180, 300, 210, ground);
        page.raw('q /Mix gs').text(72, 200, SECRET, { color }).raw('Q');
    }, { resources: `/ExtGState << /Mix << /BM /${mode} >> >>` }];
    await without(...mixed('Screen', '0 0 0'));
    await without(...mixed('Multiply', '1 1 1', '0 0 0.4'));
    await without(...mixed('Overlay', '0 0 0'));
    // As printers lay black over what is there
    for (const [mode, color, ground] of [['Multiply', '0 0 0'], ['Multiply', '0 0 0', '1 1 0.6'], ['Darken', '0.5 0 0'], ['Screen', '1 1 1', '0 0 0.4']]) {
        const result = await convert(...mixed(mode, color, ground));
        assert.ok(result.content.includes(SECRET), mode);
        assert.ok(!result.codes.includes('pdfCoveredText') && !result.codes.includes('pdfFadedText'), mode);
    }
});

test('yellow too pale to be read on white is reported, a full yellow isn\'t', async () => {
    const pale = await convert(page => page.text(72, 200, SECRET, { color: '1 1 0.75' }));
    assert.ok(pale.content.includes(SECRET) && pale.codes.includes('pdfWhiteText') && !pale.codes.includes('pdfCoveredText'));
    const yellow = await convert(page => page.text(72, 200, SECRET, { color: '1 1 0' }));
    assert.ok(yellow.content.includes(SECRET) && !yellow.codes.includes('pdfWhiteText'));
});

test('a thick line hides what is under it, not the letters past its flat ends', async () => {
    const bar = cap => page => page.text(72, 200, 'Toplam 1250 Gizli TL').raw(`q ${cap} J 14 w 0 0 0 RG 138 ${page.height - 196} m 168 ${page.height - 196} l S Q`);
    const flat = await without(bar(0));
    assert.ok(texts(flat).some(text => /^Toplam 1250 █+ TL$/.test(text)), texts(flat).join('|'));
    // Square ends reach half its width further
    const square = await without(bar(2));
    assert.ok(!square.content.includes('1250 '));
});

test('a font of negative size stands upright through its matrix, and is hidden where it shows', async () => {
    const upside = 'BT /T -12 Tf 0 0 0 rg -1 0 0 -1 72 Y Tm (Gizli Tutar) Tj ET';
    const draw = bar => page => page.raw(upside.replace('Y', page.height - 200)).fill(66, ...bar, '0 0 0');
    await without(draw([189, 150, 203]));
    const below = await convert(draw([203, 150, 214]));
    assert.ok(below.content.includes('Gizli Tutar') && !below.codes.includes('pdfCoveredText'));
});

test('a thick line drawn as a remark without a look of its own blacks out the name under it', async () => {
    const line = page => `/Subtype /Ink /Rect [66 ${page.height - 206} 180 ${page.height - 186}] /C [0 0 0] /BS << /W 14 >> /InkList [[72 ${page.height - 196} 170 ${page.height - 196}]] /F 4`;
    const result = await convert(page => page.text(72, 200, SECRET).annotate(line(page)));
    assert.ok(!result.content.includes('Gizli'), result.content);
    assert.ok(result.codes.includes('pdfCoveredText'));
});

test('text painted with a pattern or gradient in the color of what it stands on doesn\'t show', async () => {
    const codes = Array.from('Gizli kelime', char => char.charCodeAt(0));
    const write = page => page.codes(72, 200, codes, { font: 'T', bytes: 1, state: '/Pattern cs /P scn' });
    const tile = (data, more) => ({ resources: '/Pattern << /P @tile >>', objects: { tile: cell(data, more) } });
    const gradient = (from, to) => ({ resources: `/Pattern << /P << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [60 0 400 0] /Extend [true true] ` +
        `/Function << /FunctionType 2 /Domain [0 1] /C0 [${from}] /C1 [${to}] /N 1 >> >> >> >>` });
    const bar = page => write(page.fill(60, 180, 300, 210, '0 0 0'));
    const [black, white] = ['0 0 0', '1 1 1'].map(color => tile(`${color} rg 0 0 10 10 re f`));
    for (const options of [black, gradient('0 0 0', '0 0 0')]) assert.match((await without(bar, options)).content, /█/);
    // A tile that draws nothing
    await without(write, tile('0 0 10 10 re n'));
    // White on the bare page is written in white, as white text is
    for (const options of [white, gradient('1 1 1', '1 1 1')]) {
        const { parsed, codes: found } = await convert(write, options);
        const run = parsed.elements.flatMap(({ runs }) => runs || []).find(({ text }) => text.includes('Gizli'));
        assert.equal(run.color, '#FFFFFF');
        assert.ok(found.includes('pdfWhiteText') && !found.includes('pdfCoveredText'));
    }
    // What shows is written: another color, a pattern with gaps, one made of text
    for (const options of [black, gradient('0 0 0.6', '0.6 0 0'), tile('0 0 0 rg 0 0 10 6 re f'),
        tile('BT /H 14 Tf 10 14 Td (DESEN) Tj ET', '/BBox [0 0 400 40] /XStep 400 /YStep 40')]) {
        const { content, codes: found } = await convert(write, options);
        assert.ok(content.includes('Gizli kelime') && !found.includes('pdfCoveredText') && !found.includes('pdfWhiteText'), content);
    }
});

test('outlined text is written by what shows of it: its outline, where the letters are transparent', async () => {
    const options = { resources: '/ExtGState << /None << /ca 0 >> /Hint << /ca 0.05 >> /Fill << /CA 0 >> /Both << /ca 0 /CA 0 >> >>' };
    const write = (state, color) => page => page.raw(`q /${state} gs 0 0 0.6 RG 0.5 w`).text(72, 200, SECRET, { mode: 2, color }).raw('Q');
    const runOf = ({ parsed }) => parsed.elements.flatMap(({ runs }) => runs || []).find(({ text }) => text.includes('Gizli'));
    for (const [state, color] of [['None', '0 0 0'], ['None', '1 1 1'], ['Hint', '0 0 0']]) {
        const result = await convert(write(state, color), options);
        assert.equal(runOf(result) && runOf(result).color, '#000099', `${state} ${color}`);
    }
    // The letters alone, and nothing at all
    assert.ok(['#C00000', '#BF0000'].includes(runOf(await convert(write('Fill', '0.75 0 0'), options)).color));
    assert.equal(runOf(await convert(write('Both', '0 0 0'), options)), undefined);
    await without(write('Fill', '1 1 1'), options);
});
