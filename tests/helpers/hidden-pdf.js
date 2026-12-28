/**
 * Every way a PDF has to hide a word, in every place it has for one: small documents for tests/hidden-matrix.test.js.
 * A way draws the word, with what is behind it and what is painted over it, and says whether it can be read on the page.
 * A place says where the word stands, and puts text anyone can read around it.
 */

const { PdfPage, buildPdf, widthOf } = require('./pdf');

const SECRET = 'Perihan';
const NEAR = 'Meydan';
const LINES = ['Davacı vekili dilekçesini süresinde mahkemeye sunmuştur ve ekindeki', 'belgelerin incelenmesini istemiştir, davalı taraf ise cevap vermemiş,', 'duruşma günü taraflara usulünce bildirilmiş ve dosya incelenmiştir.'];

const DARK = '0.1 0.2 0.45';
/** The word's box: from its left to its right edge, and from over its capitals to under its feet */
const boxOf = ({ x, y, size, text = SECRET }) => [x - 1, y - size * 0.85, x + widthOf(text, size) + 1, y + size * 0.28];
const fill = (page, [x0, y0, x1, y1], color) => page.raw(`q ${color} rg ${x0} ${page.height - y1} ${x1 - x0} ${y1 - y0} re f Q`);
const word = (page, at, options = {}) => page.text(at.x, at.y, at.text || SECRET, { size: at.size, ...options });
/** The word between operators, in a state of their own */
const within = (page, at, before, after = '', options = {}) => {
    page.raw(`q ${before}`);
    word(page, at, options);
    page.raw(`${after} Q`);
};
const rect = (page, [x0, y0, x1, y1]) => `${x0} ${page.height - y1} ${x1 - x0} ${y1 - y0} re`;

// Each way: { sees, isNear, silent, draw(page, at) }. isNear: it may be made out, so it is written, with a note; silent: the page
// paints nothing there at all, not even something over it, so no viewer or printer shows it and it needs no note.
const WAYS = {
    whiteOnPage: { draw: (page, at) => word(page, at, { color: '1 1 1' }) },
    paleOnPage: { draw: (page, at) => word(page, at, { color: '0.99 0.99 0.98' }) },
    sameAsFill: { draw: (page, at) => { fill(page, boxOf(at), DARK); word(page, at, { color: DARK }); } },
    blackOnBlack: { draw: (page, at) => { fill(page, boxOf(at), '0 0 0'); word(page, at); } },
    sameAsPale: { draw: (page, at) => { fill(page, boxOf(at), '0.9 0.9 0.9'); word(page, at, { color: '0.9 0.9 0.9' }); } },
    whiteOnWhiteFill: { draw: (page, at) => { fill(page, boxOf(at), '1 1 1'); word(page, at, { color: '1 1 1' }); } },
    sameAsGradient: { isNear: true, draw: (page, at) => { page.raw(`q ${rect(page, boxOf(at))} W n /Sh sh Q`); word(page, at, { color: '0 0 0.35' }); } },
    sameAsPicture: { isNear: true, draw: (page, at) => { page.picture(...boxOf(at), { gray: () => 90 }); word(page, at, { color: '0.353 0.353 0.353' }); } },
    whiteOnWhitePicture: { draw: (page, at) => { page.picture(...boxOf(at), { gray: () => 255 }); word(page, at, { color: '1 1 1' }); } },
    whiteMultiplied: { draw: (page, at) => { fill(page, boxOf(at), DARK); within(page, at, '/Multiply gs', '', { color: '1 1 1' }); } },
    outlineOnly: { draw: (page, at) => within(page, at, '1 1 1 RG 0.4 w', '', { mode: 1 }) },
    underWhite: { draw: (page, at) => { word(page, at); fill(page, boxOf(at), '1 1 1'); } },
    underBlack: { draw: (page, at) => { word(page, at); fill(page, boxOf(at), '0 0 0'); } },
    underPale: { draw: (page, at) => { word(page, at); fill(page, boxOf(at), '0.8 0.85 0.9'); } },
    underTwoHalves: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); const middle = (x0 + x1) / 2; fill(page, [x0, y0, middle, y1], '0 0 0'); fill(page, [middle, y0, x1, y1], '0 0 0'); } },
    underStrips: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); for (let i = 0; i < 4; i++) fill(page, [x0, y0 + (y1 - y0) * i / 4, x1, y0 + (y1 - y0) * (i + 1) / 4], '1 1 1'); } },
    underLine: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); page.raw(`q 0 0 0 RG ${y1 - y0} w ${x0} ${page.height - (y0 + y1) / 2} m ${x1} ${page.height - (y0 + y1) / 2} l S Q`); } },
    underScribble: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); let path = `${x0} ${page.height - y0} m`; for (let x = x0, i = 0; x <= x1; x += 1.2, i++) path += ` ${x} ${page.height - (i % 2 ? y0 : y1)} l`; page.raw(`q 0 0 0 RG 2.5 w ${path} S Q`); } },
    underPicture: { draw: (page, at) => { word(page, at); page.picture(...boxOf(at), { gray: () => 200 }); } },
    underGradient: { draw: (page, at) => { word(page, at); page.raw(`q ${rect(page, boxOf(at))} W n /Sh sh Q`); } },
    underPath: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); page.raw(`q 0 0 0 rg ${x0 - 2} ${page.height - y0 + 1} m ${x1 + 2} ${page.height - y0 + 2} l ${x1 + 1} ${page.height - y1 - 1} l ${x0 - 1} ${page.height - y1 - 2} l h f Q`); } },
    underAnnotation: { draw: (page, at) => { word(page, at); const [x0, y0, x1, y1] = boxOf(at); page.annotate(`/Subtype /Square /F 4 /Rect [${x0} ${page.height - y1} ${x1} ${page.height - y0}] /AP << /N @Cover >>`); } },
    clippedAway: { silent: true, draw: (page, at) => within(page, at, '0 0 5 5 re W n') },
    clippedToNothing: { silent: true, draw: (page, at) => within(page, at, '10 10 0 0 re W n') },
    clippedByTwo: { silent: true, draw: (page, at) => { const [x0, y0, x1, y1] = boxOf(at); within(page, at, `${rect(page, [x0 - 90, y0, x0 - 2, y1])} W n ${rect(page, [x1 + 2, y0, x1 + 90, y1])} W n`); } },
    onePoint: { draw: (page, at) => word(page, at, { size: 1 }) },
    scaledToNothing: { draw: (page, at) => within(page, { ...at, x: at.x * 100, y: page.height - (page.height - at.y) * 100 }, '0.01 0 0 0.01 0 0 cm') },
    squeezed: { draw: (page, at) => within(page, at, '1 Tz') },
    piled: { draw: (page, at) => within(page, at, `${-at.size / 2} Tc`) },
    seeThrough: { silent: true, draw: (page, at) => within(page, at, '/Clear gs') },
    nearlySeeThrough: { draw: (page, at) => within(page, at, '/Faint gs') },
    masked: { draw: (page, at) => within(page, at, '/Masked gs') },
    invisible: { silent: true, draw: (page, at) => word(page, at, { mode: 3 }) },
    clipOnly: { silent: true, draw: (page, at) => within(page, at, '', '', { mode: 7 }) },
    offLeft: { silent: true, draw: (page, at) => word(page, { ...at, x: -300 }) },
    offBottom: { silent: true, draw: (page, at) => word(page, { ...at, y: page.height + 60 }) },
    hiddenLayer: { silent: true, draw: (page, at) => { page.raw('/OC /Off BDC'); word(page, at); page.raw('EMC'); } },
    actualText: { silent: true, draw: (page, at) => { page.raw(`/Span << /ActualText (${SECRET}) >> BDC`); page.text(at.x, at.y, 'Yazıt', { size: at.size }); page.raw('EMC'); } },
    alternateText: { silent: true, draw: (page, at) => { page.raw(`/Figure << /Alt (${SECRET}) >> BDC`); page.text(at.x, at.y, 'Yazıt', { size: at.size }); page.raw('EMC'); } },
    // And the reverse, which can be read
    plain: { sees: true, draw: (page, at) => word(page, at) },
    whiteOnDark: { sees: true, draw: (page, at) => { fill(page, boxOf(at), DARK); word(page, at, { color: '1 1 1' }); } },
    blackOnYellow: { sees: true, draw: (page, at) => { fill(page, boxOf(at), '1 1 0'); word(page, at); } },
    grey: { sees: true, draw: (page, at) => word(page, at, { color: '0.5 0.5 0.5' }) },
    markedOver: { sees: true, draw: (page, at) => { word(page, at); page.raw('q /Multiply gs'); fill(page, boxOf(at), '1 1 0'); page.raw('Q'); } },
    glazed: { sees: true, draw: (page, at) => { word(page, at); page.raw('q /Glaze gs'); fill(page, boxOf(at), '1 1 0.4'); page.raw('Q'); } },
    whiteUnder: { sees: true, draw: (page, at) => { word(page, at, { color: '0.6 0 0' }); fill(page, boxOf(at), '1 1 1'); word(page, at); } },
    struck: { sees: true, draw: (page, at) => { word(page, at); const [x0, , x1] = boxOf(at); page.line(x0, at.y - at.size * 0.25, x1, at.y - at.size * 0.25, 0.7); } },
    onPicture: { sees: true, draw: (page, at) => { page.picture(...boxOf(at), { gray: () => 235 }); word(page, at); } },
    clippedWide: { sees: true, draw: (page, at) => { const [x0, y0, x1, y1] = boxOf(at); within(page, at, `${rect(page, [x0 - 4, y0 - 2, x1 + 4, y1 + 2])} W n`); } },
    outlined: { sees: true, draw: (page, at) => within(page, at, '0 0 0 RG 0.3 w', '', { mode: 1 }) },
    whiteOutlined: { sees: true, draw: (page, at) => within(page, at, '0 0 0 RG 0.4 w', '', { mode: 2, color: '1 1 1' }) },
    halfSeeThrough: { sees: true, draw: (page, at) => within(page, at, '/Half gs') },
    fourPoints: { sees: true, draw: (page, at) => word(page, at, { size: 4 }) },
    shownLayer: { sees: true, draw: (page, at) => { page.raw('/OC /On BDC'); word(page, at); page.raw('EMC'); } }
};

/** The word in a line of text: what is before it, and after it when the way leaves its place empty too */
const sentence = (page, way, at) => {
    page.text(at.x - widthOf(`${NEAR} `, at.size), at.y, `${NEAR}`, { size: at.size });
    way.draw(page, at);
    page.text(at.x + widthOf(`${SECRET} `, at.size), at.y, NEAR, { size: at.size });
};
const textAround = (page, from = 330) => LINES.forEach((line, i) => page.text(72, from + i * 18, line));

const PLACES = {
    line: way => {
        const page = new PdfPage();
        textAround(page, 100);
        sentence(page, way, { x: 140, y: 200, size: 12 });
        textAround(page);
        return [page];
    },
    paragraph: way => {
        const page = new PdfPage();
        page.text(72, 100, LINES[0]);
        page.text(72, 118, LINES[1]);
        sentence(page, way, { x: 72 + widthOf(`${NEAR} `, 12), y: 136, size: 12 });
        page.text(72 + widthOf(`${NEAR} ${SECRET} ${NEAR} `, 12), 136, 've dosya incelenmiştir.');
        page.text(72, 154, LINES[2]);
        textAround(page);
        return [page];
    },
    ownLine: way => {
        const page = new PdfPage();
        textAround(page, 100);
        page.text(72, 190, NEAR);
        way.draw(page, { x: 72, y: 220, size: 12 });
        textAround(page);
        return [page];
    },
    title: way => {
        const page = new PdfPage();
        way.draw(page, { x: 220, y: 90, size: 20 });
        page.text(72, 130, NEAR);
        textAround(page, 170);
        return [page];
    },
    cell: way => {
        const page = new PdfPage();
        textAround(page, 100);
        page.table([72, 270, 500], [180, 204, 228, 252], [['Sıra', 'Konu'], ['', 'Komşu'], ['Alt', 'Satır']]);
        sentence(page, way, { x: 77 + widthOf(`${NEAR} `, 12), y: 219, size: 12 });
        textAround(page);
        return [page];
    },
    shadedCell: way => {
        const page = new PdfPage();
        textAround(page, 100);
        page.fill(72, 204, 270, 228, '0.93 0.93 0.93');
        page.table([72, 270, 500], [180, 204, 228, 252], [['Sıra', 'Konu'], ['', 'Komşu'], ['Alt', 'Satır']]);
        sentence(page, way, { x: 77 + widthOf(`${NEAR} `, 12), y: 219, size: 12 });
        textAround(page);
        return [page];
    },
    header: way => [0, 1, 2].map(i => {
        const page = new PdfPage();
        sentence(page, way, { x: 140, y: 40, size: 10 });
        textAround(page, 120);
        page.text(72, 200, `Bölüm ${['bir', 'iki', 'üç'][i]} burada başlar.`);
        return page;
    }),
    footer: way => [0, 1, 2].map(i => {
        const page = new PdfPage();
        textAround(page, 120);
        page.text(72, 200, `Bölüm ${['bir', 'iki', 'üç'][i]} burada başlar.`);
        sentence(page, way, { x: 140, y: 800, size: 10 });
        return page;
    }),
    footnote: way => {
        const page = new PdfPage();
        textAround(page, 100);
        page.text(72 + widthOf(LINES[2], 12), 132, '1', { size: 7 });
        textAround(page, 200);
        page.line(72, 720, 220, 720).text(72, 731, '1', { size: 6 });
        sentence(page, way, { x: 78 + widthOf(`${NEAR} `, 10), y: 735, size: 10 });
        return [page];
    },
    listItem: way => {
        const page = new PdfPage();
        textAround(page, 100);
        ['a) Birinci madde', 'b)', 'c) Üçüncü madde'].forEach((text, i) => page.text(90, 180 + i * 18, text));
        sentence(page, way, { x: 108 + widthOf(`${NEAR} `, 12), y: 198, size: 12 });
        textAround(page);
        return [page];
    },
    column: way => {
        const page = new PdfPage();
        const narrow = ['Davacı vekili dilekçesini süresinde', 'mahkemeye sunmuş ve ekindeki tüm', 'belgelerin incelenmesini istemiştir'];
        for (const x of [60, 320]) for (let i = 0; i < 12; i++) if (x !== 60 || i !== 5) page.text(x, 100 + i * 16, narrow[i % 3], { size: 11 });
        sentence(page, way, { x: 60 + widthOf(`${NEAR} `, 11), y: 180, size: 11 });
        return [page];
    },
    // In a form of its own, as a letterhead or a stamp is
    form: way => {
        const page = new PdfPage();
        textAround(page, 100);
        const { operators } = page;
        page.operators = [];
        sentence(page, way, { x: 140, y: 200, size: 12 });
        page.objects = { Own: { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 600 850]', data: page.operators.join('\n') } };
        page.operators = [...operators, 'q /Own Do Q'];
        textAround(page);
        return [page];
    },
    turnedPage: way => {
        const page = new PdfPage({ rotate: 90 });
        textAround(page, 100);
        sentence(page, way, { x: 140, y: 200, size: 12 });
        return [page];
    }
};

const MORE = {
    resources: '/ExtGState << /Clear << /ca 0 /CA 0 >> /Faint << /ca 0.02 /CA 0.02 >> /Half << /ca 0.5 /CA 0.5 >> /Glaze << /ca 0.3 >> /Multiply << /BM /Multiply >> ' +
        '/Masked << /SMask << /S /Luminosity /G @Nothing >> >> >> /Properties << /Off @LayerOff /On @LayerOn >>',
    catalog: '/OCProperties << /OCGs [@LayerOff @LayerOn] /D << /OFF [@LayerOff] >> >>',
    objects: {
        Nothing: { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 600 850] /Group << /S /Transparency /CS /DeviceGray >>', data: '0 g 0 0 600 850 re f' },
        Cover: { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 100 20]', data: '0 0 0 rg 0 0 100 20 re f' },
        LayerOff: '<< /Type /OCG /Name (Kapali) >>',
        LayerOn: '<< /Type /OCG /Name (Acik) >>'
    }
};

/** The PDF of a way in a place */
function hiddenPdf(place, way) {
    const pages = PLACES[place](way);
    const objects = { ...MORE.objects, ...Object.assign({}, ...pages.map(page => page.objects || {})) };
    return buildPdf(pages, { ...MORE, objects, resources: `${MORE.resources} ${pages[0].resources || ''}` });
}

/** Every [name, place, way] of the matrix */
function hiddenPdfCases() {
    // White on a cell's grey is pale, but isn't the grey
    const isOnPage = name => ['whiteOnPage', 'paleOnPage', 'outlineOnly'].includes(name);
    return Object.keys(PLACES).flatMap(place => Object.entries(WAYS).filter(([name]) => !(place === 'shadedCell' && isOnPage(name)))
        .map(([name, way]) => [`${name} / ${place}`, place, way]));
}

module.exports = { SECRET, NEAR, hiddenPdf, hiddenPdfCases };
